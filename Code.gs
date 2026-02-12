// --- 1. CONFIGURATION ---
const CONFIG = {
  SHEET_ID: '1P6UNxOO9ko3WwZUpIdUrxjWGtqsl1_ujqy1V6eSnwNk', 
  IMAGE_FOLDER_ID: '1A3u5SD9uL_UHnPaBSRMZP_-jBWiOrv67',   
  PDF_FOLDER_ID: '1RuhBzQMhefUYibq3iOzEwzFk-GFEScw6',     
  LOGO_FILE_ID: '12h3YEkm2ApiynNrTpwseq1ALar2j87rF',      
  SHEET_NAME_DATA: 'ข้อมูล',
  SHEET_NAME_GROUP: 'กลุ่ม',
  SHEET_NAME_VILLAGE: 'หมู่บ้าน'
};

function doGet() {
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('ระบบรายงานการเข้าฐาน')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function getDropdownData() {
  const ss = SpreadsheetApp.openById(CONFIG.SHEET_ID);
  const getList = (sheetName) => {
    const sheet = ss.getSheetByName(sheetName);
    if (!sheet || sheet.getLastRow() < 2) return [];
    return sheet.getRange(2, 1, sheet.getLastRow() - 1, 1).getValues().flat().filter(String);
  };
  return { 
    groups: getList(CONFIG.SHEET_NAME_GROUP), 
    villages: getList(CONFIG.SHEET_NAME_VILLAGE), 
    logoId: CONFIG.LOGO_FILE_ID
  };
}

function processForm(formObject) {
  try {
    const timestamp = new Date();
    let imageUrl = "", imageFileId = "";
    
    if (formObject.imageFile && formObject.imageFile.length > 0) {
      const folder = DriveApp.getFolderById(CONFIG.IMAGE_FOLDER_ID);
      const blob = formObject.imageFile;
      if (!blob.getContentType().startsWith('image/')) throw new Error("ไฟล์ไม่ใช่รูปภาพ");
      const file = folder.createFile(blob);
      file.setName("IMG_" + Utilities.formatDate(timestamp, "GMT+7", "yyyyMMdd_HHmmss"));
      imageUrl = file.getUrl();
      imageFileId = file.getId(); 
    } else {
       throw new Error("กรุณาอัปโหลดรูปภาพ");
    }

    const ss = SpreadsheetApp.openById(CONFIG.SHEET_ID);
    let sheet = ss.getSheetByName(CONFIG.SHEET_NAME_DATA);
    if (!sheet) {
      sheet = ss.insertSheet(CONFIG.SHEET_NAME_DATA);
      sheet.appendRow(["ประทับเวลา", "กลุ่ม", "หมู่บ้าน", "รายละเอียด", "ลิงก์รูปภาพ", "ลิงก์ PDF", "ImageID"]);
    }
    
    sheet.appendRow([timestamp, formObject.groupName, formObject.villageName, formObject.details, imageUrl, "WAITING", imageFileId]);
    return { status: 'success' };
  } catch (e) {
    return { status: 'error', message: e.message };
  }
}

// --- ฟังก์ชันสร้าง PDF แบบสั่งกด (Manual) ---
function manualPdfProcess() {
  const ss = SpreadsheetApp.openById(CONFIG.SHEET_ID);
  const sheet = ss.getSheetByName(CONFIG.SHEET_NAME_DATA);
  if (!sheet || sheet.getLastRow() < 2) return { count: 0 };

  const dataRange = sheet.getDataRange();
  const values = dataRange.getValues();
  let processedCount = 0;
  
  // วนลูปหาแถวที่เป็น WAITING
  for (let i = 1; i < values.length; i++) {
    const row = values[i];
    const pdfStatus = row[5]; 
    
    if (pdfStatus === "WAITING") {
      try {
        const timestamp = new Date(row[0]);
        const dataObj = { groupName: row[1], villageName: row[2], details: row[3] };
        const imageId = row[6];

        const pdfUrl = generatePdfFile(dataObj, timestamp, imageId);
        sheet.getRange(i + 1, 6).setValue(pdfUrl); // อัปเดตลิงก์ลง Sheet
        processedCount++;
      } catch (err) {
        sheet.getRange(i + 1, 6).setValue("ERROR: " + err.message);
      }
    }
  }
  return { count: processedCount };
}

function getRecentReports() {
  const ss = SpreadsheetApp.openById(CONFIG.SHEET_ID);
  const sheet = ss.getSheetByName(CONFIG.SHEET_NAME_DATA);
  if (!sheet || sheet.getLastRow() < 2) return [];
  const rows = sheet.getDataRange().getValues().slice(1);
  return rows.reverse().slice(0, 20).map(row => ({
    time: Utilities.formatDate(new Date(row[0]), "GMT+7", "HH:mm"),
    group: row[1],
    village: row[2],
    pdfStatus: row[5]
  }));
}

function formatThaiDate(date) {
  const months = ["มกราคม", "กุมภาพันธ์", "มีนาคม", "เมษายน", "พฤษภาคม", "มิถุนายน", "กรกฎาคม", "สิงหาคม", "กันยายน", "ตุลาคม", "พฤศจิกายน", "ธันวาคม"];
  return `${date.getDate()} ${months[date.getMonth()]} ${date.getFullYear() + 543} เวลา ${Utilities.formatDate(date, "GMT+7", "HH:mm")} น.`;
}

function generatePdfFile(data, date, imageId) {
  let imageHtml = '<div style="background:#eee; height:100%; display:flex; align-items:center; justify-content:center;">ไม่พบรูปภาพ</div>';
  if (imageId) {
    try {
      const imgBlob = DriveApp.getFileById(imageId).getBlob();
      const b64 = Utilities.base64Encode(imgBlob.getBytes());
      imageHtml = `<img src="data:${imgBlob.getContentType()};base64,${b64}" style="max-width:100%; max-height:400px; object-fit:contain; border:1px solid #ddd;">`;
    } catch (e) {}
  }
  
  let logoHtml = "";
  try {
    const logoBlob = DriveApp.getFileById(CONFIG.LOGO_FILE_ID).getBlob();
    const logoB64 = Utilities.base64Encode(logoBlob.getBytes());
    logoHtml = `<img src="data:${logoBlob.getContentType()};base64,${logoB64}" style="height:60px;">`;
  } catch (e) {}

  const htmlContent = `
    <html><head><link href="https://fonts.googleapis.com/css2?family=Sarabun:wght@300;400;700&display=swap" rel="stylesheet"><style>@page{size:A4;margin:0}body{font-family:'Sarabun',sans-serif;padding:2cm}.header-table{width:100%;border-bottom:2px solid #d35400;margin-bottom:20px}.header-title{font-size:18px;font-weight:bold}.info-box{width:100%;border-collapse:collapse;margin-bottom:15px}.info-box th,.info-box td{border:1px solid #ddd;padding:8px}.info-box th{background:#f8f9fa;width:25%}.img-container{text-align:center;height:420px;display:flex;align-items:center;justify-content:center}.footer{margin-top:20px;text-align:right;font-size:12px;color:#888;border-top:1px solid #eee}</style></head>
    <body>
      <table class="header-table"><tr><td width="80">${logoHtml}</td><td><div class="header-title">รายงานผลการเข้าฐานกิจกรรม</div><div>โรงเรียนอรัญประเทศ</div></td><td align="right" style="font-size:12px;vertical-align:bottom">${formatThaiDate(date)}</td></tr></table>
      <table class="info-box"><tr><th>กลุ่ม</th><td>${data.groupName}</td><th>หมู่บ้าน</th><td>${data.villageName}</td></tr></table>
      <div><b>รายละเอียด:</b><div style="border:1px solid #ddd;padding:10px;margin:5px 0 15px;background:#fafafa">${data.details}</div></div>
      <div><b>ภาพประกอบ:</b><div class="img-container">${imageHtml}</div></div>
      <div class="footer">ระบบรายงานผลออนไลน์</div>
    </body></html>`;
  
  const blob = Utilities.newBlob(htmlContent, MimeType.HTML).setName("Report_" + Utilities.formatDate(date, "GMT+7", "yyyyMMdd_HHmm"));
  return DriveApp.getFolderById(CONFIG.PDF_FOLDER_ID).createFile(blob.getAs(MimeType.PDF)).getUrl();
}
