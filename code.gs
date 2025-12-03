// ====================================
// ======== إعدادات عامة ==============
// ====================================

const MAIN_SHEET_NAME = 'Data';
const DETAILS_SHEET_NAME = 'تفاصيل المساحات';
const VIOLATIONS_SHEET_NAME = 'التعديات';

function doGet() {
  createMainSheetIfNotExists();
  createDetailsSheetIfNotExists();
  createViolationsSheetIfNotExists();
  return HtmlService.createTemplateFromFile('index')
    .evaluate()
    .setTitle('نظام الإيجارات الزراعية المتكامل')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// ====================================
// ======== دوال المساعدة (Helpers) ===
// ====================================

function getSheetByName(name) {
  const ss = SpreadsheetApp.getActive();
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
  }
  return sheet;
}

function createDetailsSheetIfNotExists() {
  const sheet = getSheetByName(DETAILS_SHEET_NAME);
  if (sheet.getLastRow() === 0) {
    const headers = ['اسم المستأجر', 'الناحية', 'الحوض', 'السهم', 'القيراط', 'الفدان', 'الموقع'];
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight("bold").setBackground("#f1f1f1");
  }
  return sheet;
}

function createViolationsSheetIfNotExists() {
  const sheet = getSheetByName(VIOLATIONS_SHEET_NAME);
  if (sheet.getLastRow() === 0) {
    const headers = ['اسم المستأجر', 'نوع التعدي', 'المساحة م2', 'وصف التعدي', 'الإجراء المتخذ', 'تاريخ التسجيل'];
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.getRange(1, 1, 1, headers.length)
         .setBackground("#d9534f")
         .setFontColor("white")
         .setFontWeight("bold")
         .setHorizontalAlignment("center");
  }
  return sheet;
}

function createMainSheetIfNotExists() {
  const sheet = getSheetByName(MAIN_SHEET_NAME);
  if (sheet.getLastRow() === 0) {
    const headers = ['الجريدة', 'اسم المستأجر', 'الناحية', 'السهم', 'القيراط', 'الفدان', 'التعديات', 'واضع اليد', 'رابط الموقع', 'ملاحظات'];
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight("bold").setBackground("#e0e0e0");
  }
  return sheet;
}

// ====================================
// ======== دوال البيانات والبحث ======
// ====================================

/**
 * تبحث عن البيانات بناءً على استعلام المستخدم (لتحسين الأداء)
 */
function searchData(query) {
  const ws = createMainSheetIfNotExists();
  const lastRow = ws.getLastRow();
  if (lastRow < 2) return [];
  
  const data = ws.getRange(2, 1, lastRow - 1, ws.getLastColumn()).getValues();
  
  if (!query || query.trim() === "") return [];

  const lowerQuery = query.toLowerCase();
  
  // تصفية البيانات وإرجاع الصفوف التي تطابق البحث مع رقم الصف الحقيقي
  return data
    .map((row, index) => ({ data: row, rowIndex: index })) 
    .filter(item => {
      const rowStr = item.data.join(' ').toLowerCase();
      return rowStr.includes(lowerQuery);
    })
    .map(item => ({...item, rowIndex: item.rowIndex})); 
}

function addData(record) {
  const ws = createMainSheetIfNotExists();
  ws.appendRow(record);
  return "تمت إضافة المستأجر بنجاح";
}

function updateData(rowIndex, record) {
  const ws = createMainSheetIfNotExists();
  // +2 لأن البيانات تبدأ من الصف الثاني ولأن المصفوفة تبدأ من 0
  ws.getRange(parseInt(rowIndex) + 2, 1, 1, record.length).setValues([record]);
  return "تم التحديث بنجاح";
}

function deleteData(rowIndex) {
  const ws = createMainSheetIfNotExists();
  ws.deleteRow(parseInt(rowIndex) + 2);
  return "تم الحذف بنجاح";
}

// ====================================
// ======== دوال تفاصيل المساحات ======
// ====================================

function getAreaDetails(tenantName) {
  const ws = createDetailsSheetIfNotExists();
  const lastRow = ws.getLastRow();
  if (lastRow < 2) return [];
  
  const data = ws.getRange(2, 1, lastRow - 1, ws.getLastColumn()).getValues();
  // [الصف في الشيت, اسم المستأجر, الناحية, الحوض, السهم, القيراط, الفدان, الموقع]
  return data
    .map((row, index) => [index + 2, ...row]) 
    .filter(row => row[1] === tenantName);
}

function addAreaDetail(record) {
  const ws = createDetailsSheetIfNotExists();
  ws.appendRow(record);
  return "تمت إضافة القطعة";
}

function updateAreaDetail(sheetRowIndex, record) {
  const ws = createDetailsSheetIfNotExists();
  ws.getRange(parseInt(sheetRowIndex), 1, 1, record.length).setValues([record]);
  return "تم تعديل القطعة";
}

function deleteAreaDetail(sheetRowIndex) {
  const ws = createDetailsSheetIfNotExists();
  ws.deleteRow(parseInt(sheetRowIndex));
  return "تم حذف القطعة";
}

// ====================================
// ======== دوال التعديات =============
// ====================================

function getViolations(tenantName) {
  const ws = createViolationsSheetIfNotExists();
  const lastRow = ws.getLastRow();
  if (lastRow < 2) return [];

  const data = ws.getRange(2, 1, lastRow - 1, ws.getLastColumn()).getValues();
  // [الصف في الشيت, اسم المستأجر, نوع التعدي, المساحة م2, وصف التعدي, الإجراء المتخذ, تاريخ التسجيل]
  return data
    .map((row, index) => [index + 2, ...row])
    .filter(row => row[1] === tenantName);
}

function addViolation(record) {
  const ws = createViolationsSheetIfNotExists();
  const timestamp = new Date().toLocaleDateString('ar-EG');
  ws.appendRow([...record, timestamp]); 
  return "تم تسجيل التعدي";
}

function updateViolation(sheetRowIndex, record) {
  const ws = createViolationsSheetIfNotExists();
  ws.getRange(parseInt(sheetRowIndex), 1, 1, record.length).setValues([record]);
  return "تم تعديل التعدي بنجاح";
}

function deleteViolation(sheetRowIndex) {
  const ws = createViolationsSheetIfNotExists();
  ws.deleteRow(parseInt(sheetRowIndex));
  return "تم حذف التعدي";
}

// ====================================
// ======== المزامنة (Offline) ========
// ====================================

/**
 * تتلقى مجموعة من العمليات المنفذة أوفلاين وتنفذها مجمعة على السيرفر
 */
function syncBatchOperations(operations) {
  try {
    let results = [];
    operations.forEach(op => {
      try {
        if(op.type === 'addMain') addData(op.data);
        if(op.type === 'updateMain') updateData(op.rowIndex, op.data);
        if(op.type === 'addDetail') addAreaDetail(op.data);
        if(op.type === 'addViolation') addViolation(op.data);
        results.push({id: op.id, status: 'success'});
      } catch (err) {
        results.push({id: op.id, status: 'error', msg: err.message});
      }
    });
    return "تمت مزامنة العمليات بنجاح";
  } catch (e) {
    // في حالة فشل العملية كلها (نادر)
    throw new Error("فشل المزامنة العامة: " + e.message);
  }
}