/**
 * ============================================================
 *  ميزانية المدارس — Google Apps Script Backend (Code.gs)
 * ============================================================
 * أبرز التحسينات على النسخة السابقة:
 *  1) أمان: كل fileId/قالب يجب أن يكون داخل مجلد FOLDER_ID — يمنع أي شخص
 *     يملك رابط الويب من قراءة أو تعديل ملفات أخرى تملكها الحساب.
 *  2) LockService لمنع تعارض الكتابة عند الحفظ من أكثر من تبويب في نفس الوقت.
 *  3) رفع PDF: التحقق أنه ملف PDF حقيقي وحجمه ≤ 10MB، وإنشاء النسخة الجديدة
 *     قبل حذف القديمة (حتى لا يضيع الملف القديم إذا فشل الإنشاء).
 *  4) الحفظ بكتابة دفعة واحدة (setValues) بدل خانة-خانة: أسرع وأقل استهلاك
 *     لحصص Drive/Sheets.
 *  5) إصلاح خطأ صف "المجموع" عند إنشاء مدرسة بدون معلمين (مرجع دائري في
 *     صيغة SUM كانت النسخة القديمة تكتبها بصف N2:N1).
 *  6) إعادة تسمية ملف المدرسة على Drive عند تغيير الاسم من الواجهة.
 *  7) رسائل خطأ أوضح + تسجيل الأخطاء في سجل التنفيذ (Executions).
 *
 * ملاحظة على النشر: Deploy as Web App — Execute as: Me.
 * (التحقق من المجلد أعلاه يظل ضرورياً حتى لو كان الوصول للرابط عاماً)
 */

const FOLDER_ID = '1VW6tkWSpJop3PLqGwDA5gb2_uZL_c9nv'; // مجلد "ميزانية المدارس"
const TEMPLATE_FILE_ID = ''; // اختياري: معرّف قالب ثابت داخل المجلد؛ لو فارغ يُستخدم الملف الذي يمرره العميل
const MAX_PDF_BYTES = 10 * 1024 * 1024; // الحد الأقصى لملف PDF: 10 ميجابايت

// ---------------------------------------------------------------
// نقاط الدخول
// ---------------------------------------------------------------

function doGet(e) {
  const action = (e && e.parameter && e.parameter.action) || 'listSchools';
  try {
    if (action === 'listSchools') {
      return jsonResponse(listSchools());
    }
    if (action === 'getSchoolData') {
      const fileId = e.parameter && e.parameter.fileId;
      if (!fileId) throw new Error('معامل fileId مفقود');
      return jsonResponse(getSchoolData(fileId));
    }
    return jsonResponse({ error: 'إجراء غير معروف: ' + action });
  } catch (err) {
    logError_(err);
    return jsonResponse({ error: friendlyError_(err) });
  }
}

function doPost(e) {
  let payload;
  try {
    if (!e || !e.postData || !e.postData.contents) {
      throw new Error('لا توجد بيانات في الطلب');
    }
    payload = JSON.parse(e.postData.contents);
  } catch (err) {
    logError_(err);
    return jsonResponse({ error: 'بيانات الطلب غير صالحة: ' + err.message });
  }

  try {
    const action = payload.action;

    if (action === 'saveSchoolData') {
      return jsonResponse(saveSchoolData(payload.fileId, payload.info, payload.grades, payload.teachers, payload.cadreSummary));
    }
    if (action === 'createSchool') {
      return jsonResponse(createNewSchool(payload.templateFileId, payload.schoolName));
    }
    if (action === 'uploadTeacherPdf') {
      return jsonResponse(uploadTeacherPdf(payload));
    }
    if (action === 'deleteSchool') {
      return jsonResponse(deleteSchool(payload.fileId));
    }
    return jsonResponse({ error: 'إجراء POST غير معروف: ' + action });
  } catch (err) {
    logError_(err);
    return jsonResponse({ error: friendlyError_(err) });
  }
}

// ---------------------------------------------------------------
// أدوات عامة
// ---------------------------------------------------------------

function jsonResponse(data) {
  return ContentService
    .createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}

function logError_(err) {
  // يظهر في محرر Apps Script ← تبويب Executions لتسهيل التتبع
  console.error(err && err.stack ? err.stack : String(err));
}

function friendlyError_(err) {
  const msg = String((err && err.message) || err || 'خطأ غير معروف');
  if (/not found|Cannot find|does not exist/i.test(msg)) return 'الملف غير موجود أو تم حذفه من Drive';
  if (/permission|access|authorized/i.test(msg)) return 'لا توجد صلاحية للوصول إلى هذا الملف';
  if (/quota|rate limit|too many/i.test(msg)) return 'تم تجاوز حد الاستخدام المؤقت — حاول بعد قليل';
  return msg;
}

function withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000); // انتظار أقصى 15 ثانية ثم إلقاء خطأ
  try {
    return fn();
  } finally {
    lock.releaseLock();
  }
}

function columnToLetter_(col) {
  let letter = '';
  let c = col;
  while (c > 0) {
    const rem = (c - 1) % 26;
    letter = String.fromCharCode(65 + rem) + letter;
    c = Math.floor((c - 1) / 26);
  }
  return letter;
}

function sumFormula_(colIdx0, totalRowNum) {
  const L = columnToLetter_(colIdx0 + 1);
  return `=SUM(${L}2:${L}${totalRowNum - 1})`;
}

// ---------------------------------------------------------------
// التحقق الأمني: الملف يجب أن يكون داخل مجلد التطبيق
// ---------------------------------------------------------------

function assertSchoolFile_(fileId) {
  let file;
  try {
    file = DriveApp.getFileById(String(fileId));
  } catch (_) {
    throw new Error('الملف غير موجود أو ليس لديك صلاحية الوصول إليه');
  }
  if (file.isTrashed()) {
    throw new Error('الملف محذوف');
  }
  if (!isInsideAppFolder_(file)) {
    throw new Error('الملف خارج مجلد الميزانية — تم رفض العملية');
  }
  return file;
}

function isInsideAppFolder_(file) {
  const seen = {};
  const queue = [];
  const parents = file.getParents();
  while (parents.hasNext()) queue.push(parents.next());

  while (queue.length) {
    const folder = queue.shift();
    const id = folder.getId();
    if (seen[id]) continue;
    seen[id] = true;
    if (id === FOLDER_ID) return true;
    const ps = folder.getParents();
    while (ps.hasNext()) queue.push(ps.next());
  }
  return false;
}

function assertPdfBytes_(bytes) {
  const probeLen = Math.min(bytes.length, 1024);
  let head = '';
  for (let i = 0; i < probeLen; i++) head += String.fromCharCode(bytes[i]);
  if (head.indexOf('%PDF') === -1) {
    throw new Error('الملف المرسل ليس ملف PDF صالح');
  }
}

// ---------------------------------------------------------------
// المجلدات والأسماء
// ---------------------------------------------------------------

function sanitizeDriveName_(name, fallback) {
  const cleaned = String(name || fallback || '')
    .replace(/[\\/:*?"<>|#%]/g, '_')
    .replace(/\s+/g, ' ')
    .trim();
  return cleaned || fallback || 'item';
}

function firstActiveFolder_(parentFolder, name) {
  const it = parentFolder.getFoldersByName(name);
  while (it.hasNext()) {
    const f = it.next();
    if (!f.isTrashed()) return f; // تجاهل المجلدات المحذوفة (سلة المحذوفات)
  }
  return null;
}

function getOrCreateSchoolFolder_(parentFolder, schoolName, fileId) {
  const safeSchool = sanitizeDriveName_(schoolName, 'مدرسة');
  const suffix = fileId ? String(fileId).slice(-6) : '';
  const targetName = suffix ? `${safeSchool}_${suffix}` : safeSchool;

  const existing = firstActiveFolder_(parentFolder, targetName);
  if (existing) return existing;

  // توافق خلفي: لو وُجد مجلد قديم باسم المدرسة فقط نستخدمه
  const legacy = firstActiveFolder_(parentFolder, safeSchool);
  if (legacy) return legacy;

  return parentFolder.createFolder(targetName);
}

// ---------------------------------------------------------------
// أعمدة PDF في ورقة Teachers
// ---------------------------------------------------------------

function ensurePdfColumnsWithFormat_(sheet, minRows) {
  const rowCount = Math.max(2, sheet.getLastRow(), minRows || 2);
  let headers = sheet.getRange(1, 1, 1, Math.max(1, sheet.getLastColumn())).getValues()[0];
  const needed = ['رابط PDF', 'معرّف PDF'];

  needed.forEach((colName) => {
    if (headers.indexOf(colName) === -1) {
      const prevCol = sheet.getLastColumn();
      const newCol = prevCol + 1;
      sheet.getRange(1, newCol).setValue(colName);
      if (prevCol >= 1) {
        sheet.getRange(1, prevCol, rowCount, 1)
          .copyFormatToRange(sheet, newCol, newCol, 1, rowCount);
      }
      headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    }
  });

  return headers;
}

function savePdfLinkToSheet_(fileId, teacherCode, teacherName, pdfUrl, pdfFileId) {
  if (!fileId) return;
  try {
    const ss = SpreadsheetApp.openById(fileId);
    const teachersSheet = ss.getSheetByName('Teachers');
    if (!teachersSheet) return;

    const lastRow = teachersSheet.getLastRow();
    if (lastRow < 2) return;

    const headers = ensurePdfColumnsWithFormat_(teachersSheet, lastRow);
    const urlCol = headers.indexOf('رابط PDF') + 1;
    const idCol = headers.indexOf('معرّف PDF') + 1;
    const codeCol = headers.indexOf('كود المعلم');
    const nameCol = headers.indexOf('الاسم');

    if (urlCol <= 0 || idCol <= 0) return;

    const values = teachersSheet.getRange(2, 1, lastRow - 1, headers.length).getValues();
    const targetCode = String(teacherCode || '').trim();
    const targetName = String(teacherName || '').trim();

    for (let i = 0; i < values.length; i++) {
      const row = values[i];
      if (String(row[0] || '').includes('المجموع')) continue;

      const rowCode = codeCol >= 0 ? String(row[codeCol] || '').trim() : '';
      const rowName = nameCol >= 0 ? String(row[nameCol] || '').trim() : '';

      const matchByCode = targetCode && rowCode && rowCode === targetCode;
      const matchByName = targetName && rowName && rowName === targetName;

      if (matchByCode || matchByName) {
        const sheetRow = i + 2;
        teachersSheet.getRange(sheetRow, urlCol).setValue(pdfUrl);
        teachersSheet.getRange(sheetRow, idCol).setValue(pdfFileId);
        break;
      }
    }
  } catch (_) {
    // لا نوقف عملية الرفع إذا تعذر التحديث المباشر للشيت
  }
}

// ---------------------------------------------------------------
// رفع PDF حالة المعلم
// ---------------------------------------------------------------

function uploadTeacherPdf(payload) {
  const fileId = payload.fileId || '';
  if (!fileId) throw new Error('fileId مفقود — احفظ المدرسة على Drive أولاً');
  assertSchoolFile_(fileId);

  // التحقق من الملف قبل أي عملية حذف أو إنشاء
  const base64 = String(payload.base64Data || '');
  if (!base64) throw new Error('لم يتم إرسال أي ملف');
  let bytes;
  try {
    bytes = Utilities.base64Decode(base64);
  } catch (_) {
    throw new Error('بيانات الملف غير صالحة');
  }
  if (!bytes.length) throw new Error('ملف PDF فارغ');
  if (bytes.length > MAX_PDF_BYTES) {
    throw new Error('حجم الملف يتجاوز الحد المسموح (10 ميجابايت)');
  }
  assertPdfBytes_(bytes);

  let schoolName = payload.schoolName || '';
  if (!schoolName) {
    try {
      schoolName = SpreadsheetApp.openById(fileId).getName();
    } catch (_) {
      schoolName = fileId;
    }
  }

  return withLock_(function () {
    const rootFolder = DriveApp.getFolderById(FOLDER_ID);
    const schoolFolder = getOrCreateSchoolFolder_(rootFolder, schoolName, fileId);
    const safeTeacher = sanitizeDriveName_(payload.teacherName, 'معلم');
    const codePart = payload.teacherCode ? sanitizeDriveName_(payload.teacherCode, '') + '_' : '';
    const fileName = `${codePart}${safeTeacher}_بيان_حالة.pdf`;

    // إنشاء النسخة الجديدة أولاً — ثم حذف النسخ القديمة بنفس الاسم
    // (بهذا لا يضيع الملف السابق إذا فشل إنشاء الجديد)
    const blob = Utilities.newBlob(bytes, 'application/pdf', fileName);
    const file = schoolFolder.createFile(blob);

    const oldFiles = schoolFolder.getFilesByName(fileName);
    while (oldFiles.hasNext()) {
      const old = oldFiles.next();
      if (old.getId() !== file.getId()) old.setTrashed(true);
    }

    const pdfUrl = file.getUrl();
    const pdfFileId = file.getId();

    // حفظ احتياطي فوري للرابط والمعرّف في شيت Teachers
    savePdfLinkToSheet_(fileId, payload.teacherCode, payload.teacherName, pdfUrl, pdfFileId);

    return {
      success: true,
      fileId: pdfFileId,
      url: pdfUrl,
      folderId: schoolFolder.getId(),
      folderName: schoolFolder.getName(),
      folderUrl: schoolFolder.getUrl(),
      fileName: file.getName()
    };
  });
}

// ---------------------------------------------------------------
// قائمة المدارس وبيانات المدرسة
// ---------------------------------------------------------------

function listSchools() {
  const folder = DriveApp.getFolderById(FOLDER_ID);
  const files = folder.getFilesByType(MimeType.GOOGLE_SHEETS);
  const schools = [];
  while (files.hasNext()) {
    const f = files.next();
    if (f.isTrashed()) continue; // المدرسة المحذوفة تظهر في سلة المحذوفات فقط
    schools.push({
      id: f.getId(),
      name: f.getName(),
      url: f.getUrl(),
      lastUpdated: f.getLastUpdated()
    });
  }
  return { schools };
}

/**
 * حذف مدرسة: ينقل ملفها ومجلد ملفات PDF إلى سلة المحذوفات على Drive
 * (قابل للاسترجاع من سلة Google Drive خلال 30 يوماً).
 */
function deleteSchool(fileId) {
  if (!fileId) throw new Error('fileId مفقود');
  const file = assertSchoolFile_(fileId);

  return withLock_(function () {
    const suffix = String(fileId).slice(-6);
    const safeSchool = sanitizeDriveName_(file.getName(), 'مدرسة');

    // حذف مجلد المدرسة (ملفات بيان الحالة PDF) إن وُجد
    const rootFolder = DriveApp.getFolderById(FOLDER_ID);
    const folders = rootFolder.getFolders();
    const toTrash = [];
    while (folders.hasNext()) {
      const f = folders.next();
      if (f.isTrashed()) continue;
      const fname = f.getName();
      if (fname.endsWith('_' + suffix) || fname === safeSchool) {
        toTrash.push(f);
      }
    }
    toTrash.forEach((f) => f.setTrashed(true));

    file.setTrashed(true);

    return { success: true, id: fileId, trashedFolders: toTrash.length };
  });
}

function getSchoolData(fileId) {
  assertSchoolFile_(fileId);

  const ss = SpreadsheetApp.openById(fileId);
  const infoSheet = ss.getSheetByName('School_Info');
  const teachersSheet = ss.getSheetByName('Teachers');
  const quotasSheet = ss.getSheetByName('Quotas_Ref');
  if (!infoSheet || !teachersSheet) {
    throw new Error('بنية الملف غير صحيحة: توجد أوراق School_Info / Teachers');
  }

  const metaRange = infoSheet.getRange('A2:B7').getValues();
  const info = {};
  metaRange.forEach(row => { if (row[0]) info[row[0]] = row[1]; });

  const gradesRange = infoSheet.getRange('A10:C15').getValues();
  const grades = gradesRange.map(r => ({ grade: r[0], classes: r[1], periods: r[2] }));

  const summaryRange = infoSheet.getRange('A19:B28').getValues();
  const summary = {};
  summaryRange.forEach(r => { if (r[0]) summary[r[0]] = r[1]; });

  const rawCadreJson = infoSheet.getRange('D19').getValue();
  let cadreSummary = {};
  if (rawCadreJson) {
    try { cadreSummary = JSON.parse(String(rawCadreJson)); } catch (_) { cadreSummary = {}; }
  }

  const tValues = teachersSheet.getDataRange().getValues();
  const headers = tValues[0];
  const teachers = [];
  for (let i = 1; i < tValues.length; i++) {
    if (!tValues[i][1] || String(tValues[i][0]).includes('المجموع')) continue;
    const obj = {};
    headers.forEach((h, idx) => { obj[h] = tValues[i][idx]; });
    teachers.push(obj);
  }

  const quotas = quotasSheet ? quotasSheet.getDataRange().getValues() : [];

  return { info, grades, summary, cadreSummary, teachers, quotas };
}

// ---------------------------------------------------------------
// حفظ بيانات المدرسة (كتابة دفعة واحدة قدر الإمكان)
// ---------------------------------------------------------------

function saveSchoolData(fileId, info, grades, teachers, cadreSummary) {
  assertSchoolFile_(fileId);

  return withLock_(function () {
    const ss = SpreadsheetApp.openById(fileId);
    const infoSheet = ss.getSheetByName('School_Info');
    const teachersSheet = ss.getSheetByName('Teachers');
    if (!infoSheet || !teachersSheet) {
      throw new Error('بنية الملف غير صحيحة: توجد أوراق School_Info / Teachers');
    }

    // 1) بيانات المدرسة — قراءة الحالية وكتابة العمود B كاملاً في استدعاء واحد
    if (info) {
      const keys = infoSheet.getRange('A2:A7').getValues();
      const current = infoSheet.getRange('B2:B7').getValues();
      const next = keys.map((row, idx) =>
        (row[0] && info[row[0]] !== undefined) ? [info[row[0]]] : current[idx]
      );
      infoSheet.getRange('B2:B7').setValues(next);

      // مزامنة اسم الملف على Drive مع اسم المدرسة
      const newName = String(info['اسم المدرسة'] || '').trim();
      if (newName && ss.getName() !== newName) {
        try { ss.rename(newName); } catch (_) { /* لا نفشل الحفظ بسبب التسمية */ }
      }
    }

    // 2) الصفوف — استدعاء واحد بدل 12 استدعاء
    if (grades && grades.length) {
      const gradeValues = grades.map(g => [g.classes, g.periods]);
      infoSheet.getRange(10, 2, gradeValues.length, 2).setValues(gradeValues);
    }

    // 3) ملخص الكادر اليدوي
    if (cadreSummary) {
      infoSheet.getRange('D19').setValue(JSON.stringify(cadreSummary));
    }

    // 4) المعلمون
    if (teachers) {
      const headers = ensurePdfColumnsWithFormat_(teachersSheet, teachers.length + 2);

      const lastRow = teachersSheet.getLastRow();
      if (lastRow > 1) {
        teachersSheet.getRange(2, 1, lastRow - 1, headers.length).clearContent();
      }

      if (teachers.length) {
        const quotaCol = headers.indexOf('النصاب');         // 0-based
        const assignedCol = headers.indexOf('الحصص المسندة'); // 0-based

        const rows = teachers.map((t, idx) => {
          const rowNum = idx + 2;
          return headers.map((h, colIdx) => {
            if (colIdx === 0) return idx + 1;
            if (h === 'النصاب') {
              return `=IFERROR(INDEX(Quotas_Ref!$B$2:$G$4, MATCH(School_Info!$B$6, Quotas_Ref!$A$2:$A$4, 0), MATCH(C${rowNum}, Quotas_Ref!$B$1:$G$1, 0)), "")`;
            }
            return t[h] !== undefined ? t[h] : '';
          });
        });

        // صف الإجمالي — يُكتب فقط عند وجود معلمين (كان يسبب مرجعاً دائرياً
        // في المدرسة الجديدة التي تُحفظ بقائمة معلمين فارغة)
        const totalRowNum = teachers.length + 2;
        const total = headers.map(() => '');
        total[0] = 'المجموع';
        if (quotaCol >= 0) total[quotaCol] = sumFormula_(quotaCol, totalRowNum);
        if (assignedCol >= 0) total[assignedCol] = sumFormula_(assignedCol, totalRowNum);
        rows.push(total);

        teachersSheet.getRange(2, 1, rows.length, headers.length).setValues(rows);
      }
    }

    return { success: true };
  });
}

// ---------------------------------------------------------------
// إنشاء مدرسة جديدة من قالب
// ---------------------------------------------------------------

function createNewSchool(templateFileId, schoolName) {
  const name = sanitizeDriveName_(schoolName, 'مدرسة');
  const templateId = templateFileId || TEMPLATE_FILE_ID;
  if (!templateId) throw new Error('لم يتم تحديد ملف قالب');

  // القالب يجب أن يكون داخل المجلد أيضاً (يمنع نسخ ملفات خاصة أخرى)
  assertSchoolFile_(templateId);

  return withLock_(function () {
    const folder = DriveApp.getFolderById(FOLDER_ID);
    const template = DriveApp.getFileById(templateId);
    const copy = template.makeCopy(name, folder);

    try {
      const ss = SpreadsheetApp.openById(copy.getId());
      const infoSheet = ss.getSheetByName('School_Info');
      if (infoSheet) infoSheet.getRange('B4').setValue(name);
    } catch (err) {
      logError_(err); // الملف أُنشئ بنجاح حتى لو تعذر تعبئة الاسم
    }

    return { id: copy.getId(), name: copy.getName(), url: copy.getUrl() };
  });
}
