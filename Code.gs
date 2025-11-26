/**
 * SISTEM ADMINISTRASI SMK N 1 MALUKU TENGAH
 * Backend Logic
 */

// Gunakan Script Properties untuk keamanan (Setting di Editor GAS)
function getConfig() {
  const scriptProperties = PropertiesService.getScriptProperties();
  return {
    SHEET_ID: scriptProperties.getProperty('1UI9eeEVdSMD8Kfc9c98y_4Q92HKtN8JvBgaif-d94ro') || 'MASUKKAN_ID_SHEET_DI_GAS_PROPERTIES',
    FOLDER_ID: scriptProperties.getProperty('1sLJr-wZt_AM6tINwAhqaU_LBB48I6PgE') || 'MASUKKAN_ID_FOLDER_DI_GAS_PROPERTIES',
    SHEET_NAME: 'Sheet1'
  };
}

function doGet() {
  return HtmlService.createTemplateFromFile('index')
    .evaluate()
    .setTitle('Sistem Administrasi SMK Negeri 1 Maluku Tengah')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// --- API DATA ---
function getDocuments() {
  const CONFIG = getConfig();
  try {
    const ss = SpreadsheetApp.openById(CONFIG.SHEET_ID);
    const ws = ss.getSheetByName(CONFIG.SHEET_NAME);
    const lastRow = ws.getLastRow();

    if (lastRow <= 1) return [];
    
    // Ambil data sekaligus (Batch Operation)
    const data = ws.getRange(2, 1, lastRow - 1, 7).getValues();

    return data.map((row, index) => {
      let tgl = row[0];
      if (tgl instanceof Date) {
        tgl = Utilities.formatDate(tgl, Session.getScriptTimeZone(), "dd MMM yyyy HH:mm");
      }
      return {
        rowIndex: index + 2,
        tanggal: tgl,
        nama: row[1],
        kategori: row[2],
        url: row[3],
        uploader: row[4],
        keterangan: row[5],
        fileId: row[6]
      };
    }).reverse(); // Tampilkan file terbaru di atas
  } catch (e) {
    Logger.log(e);
    return [];
  }
}

// --- API UPLOAD (OPTIMIZED) ---
function uploadFileToDrive(fileData, fileInfo) {
  const CONFIG = getConfig();
  try {
    const parentFolder = DriveApp.getFolderById(CONFIG.FOLDER_ID);

    // Manajemen Folder Kategori
    let targetFolder;
    const folders = parentFolder.getFoldersByName(fileInfo.kategori);
    targetFolder = folders.hasNext() ? folders.next() : parentFolder.createFolder(fileInfo.kategori);

    // Konversi Base64 ke Blob
    const splitBase = fileData.split(',');
    const contentType = splitBase[0].split(':')[1].split(';')[0];
    const bytes = Utilities.base64Decode(splitBase[1]);
    const blob = Utilities.newBlob(bytes, contentType, fileInfo.namaFile);

    // Simpan ke Drive
    const file = targetFolder.createFile(blob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);

    // Simpan Metadata ke Sheet
    const ss = SpreadsheetApp.openById(CONFIG.SHEET_ID);
    const ws = ss.getSheetByName(CONFIG.SHEET_NAME);
    const dateNow = new Date();

    ws.appendRow([
      dateNow,
      fileInfo.namaDokumen,
      fileInfo.kategori,
      file.getUrl(),
      fileInfo.uploader,
      fileInfo.keterangan,
      file.getId()
    ]);

    return { success: true, message: "Upload Sukses" };

  } catch (e) {
    return { success: false, message: e.toString() };
  }
}

// --- API DELETE ---
function deleteDocument(rowIndex, fileId) {
  const CONFIG = getConfig();
  try {
    const ss = SpreadsheetApp.openById(CONFIG.SHEET_ID);
    const ws = ss.getSheetByName(CONFIG.SHEET_NAME);

    ws.deleteRow(rowIndex);

    if(fileId) {
      try { DriveApp.getFileById(fileId).setTrashed(true); }
      catch(e) { Logger.log("File drive not found"); }
    }
    return { success: true };
  } catch (e) {
    return { success: false, message: e.toString() };
  }
}