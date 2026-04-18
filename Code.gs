// ==========================================
// KONFIGURASI SISTEM
// ==========================================
const SPREADSHEET_ID = "1xdtsYW4QDnnvspGk9vBBDoBI4LFDYruxAZHRS8ZCOfo"; 
const FOLDER_SURAT_MASUK = "1d_a_m21zzbfCvPNgg7KWXCG26TLSVU9b"; 
const FOLDER_SURAT_KELUAR = "1eMDNG9JLO8DA9i5LAIEYm9m3pLR_X0Db"; 

function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle("E-Arsip Digital Lapas")
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no');
}

function getSs() { 
  return SpreadsheetApp.openById(SPREADSHEET_ID); 
}

function checkLogin(username, password) {
  try {
    const sheet = getSs().getSheetByName("USERS");
    const data = sheet.getDataRange().getValues();
    const user = data.find(row => String(row[0]).trim() === username && String(row[1]).trim() === password);
    if (user) { return { success: true, user: username }; }
    return { success: false, msg: "Akses Ditolak! Username/Password Salah." };
  } catch(e) { return { success: false, msg: e.toString() }; }
}

function getData(sheetName) {
  const sheet = getSs().getSheetByName(sheetName);
  if (!sheet) return [];
  sortSheetByNomorSurat(sheetName);
  return sheet.getDataRange().getDisplayValues();
}

function getStatistik() {
  const ss = getSs();
  const m = ss.getSheetByName("SURAT_MASUK");
  const k = ss.getSheetByName("SURAT_KELUAR");
  return {
    masuk: m ? Math.max(m.getLastRow() - 1, 0) : 0,
    keluar: k ? Math.max(k.getLastRow() - 1, 0) : 0
  };
}

// FUNGSI NOMOR OTOMATIS (RESET PER BULAN)
function getNextNomorSurat(sheetName) {
  if (sheetName === "SURAT_MASUK") return "-";
  
  try {
    const sheet = getSs().getSheetByName(sheetName);
    const lastRow = sheet.getLastRow();
    if (lastRow <= 1) return "1";

    const data = sheet.getRange(2, 5, lastRow - 1, 2).getValues(); 
    const now = new Date();
    const currentBulan = (now.getMonth() + 1).toString().padStart(2, '0');
    const currentTahun = now.getFullYear().toString();
    const currentPeriode = currentTahun + "-" + currentBulan;

    let maxNum = 0;
    
    data.forEach(row => {
      let tgl = row[0] instanceof Date ? Utilities.formatDate(row[0], "GMT+8", "yyyy-MM-dd") : row[0].toString();
      let nomorFull = row[1].toString();
      
      if (tgl && tgl.includes("-")) {
        let parts = tgl.split("-");
        let periodeDb = parts[0] + "-" + parts[1]; 
        
        if (periodeDb === currentPeriode) {
          let match = nomorFull.match(/(\d+)/);
          if (match) {
            let num = parseInt(match[0]);
            if (num > maxNum) maxNum = num;
          }
        }
      }
    });

    return (maxNum + 1).toString();
  } catch (e) { return "1"; }
}

function uploadKeDrive(base64Data, fileName, targetSheet) {
  try {
    const folderId = (targetSheet === "SURAT_MASUK") ? FOLDER_SURAT_MASUK : FOLDER_SURAT_KELUAR;
    const folder = DriveApp.getFolderById(folderId);
    const contentType = base64Data.substring(5, base64Data.indexOf(';'));
    const bytes = Utilities.base64Decode(base64Data.split(',')[1]);
    const blob = Utilities.newBlob(bytes, contentType, fileName);
    const file = folder.createFile(blob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    return file.getUrl();
  } catch (e) { throw new Error("Gagal upload: " + e.toString()); }
}

function isNomorSuratExist(sheetName, nomorSurat, tanggal, excludeId) {
  if (sheetName === "SURAT_MASUK") return false;
  const sheet = getSs().getSheetByName(sheetName);
  const data = sheet.getDataRange().getDisplayValues();
  const dateParts = tanggal.split("-");
  const inputBulanTahun = dateParts[0] + "-" + dateParts[1];

  return data.some((row, i) => {
    if (i === 0) return false;
    const dbNomor = String(row[5]).trim();
    const dbTanggal = String(row[4]).trim();
    if (dbTanggal === "" || !dbTanggal.includes("-")) return false;
    const dbParts = dbTanggal.split("-");
    const dbBulanTahun = dbParts[0] + "-" + dbParts[1];
    
    if (dbNomor === String(nomorSurat).trim() && dbBulanTahun === inputBulanTahun) {
      if (excludeId && String(row[0]) === String(excludeId)) return false;
      return true;
    }
    return false;
  });
}

function sortSheetByNomorSurat(sheetName) {
  const sheet = getSs().getSheetByName(sheetName);
  const lastRow = sheet.getLastRow();
  if (lastRow > 1) {
    sheet.getRange(2, 1, lastRow - 1, sheet.getLastColumn()).sort([
      {column: 5, ascending: false}, 
      {column: 6, ascending: false}  
    ]);
  }
}

// PERBAIKAN: SIMPAN DATA DENGAN NOMOR OTOMATIS
function simpanData(sheetName, data) {
  const sheet = getSs().getSheetByName(sheetName);
  const id = new Date().getTime();
  
  // Ambil nomor otomatis di sisi server untuk keamanan
  let nomorFix = (sheetName === "SURAT_MASUK") ? "-" : getNextNomorSurat(sheetName);

  // Payload data disesuaikan dengan struktur kolom Anda
  let rowData = [
    id, 
    sheet.getLastRow(), 
    data.nomorNaskah, 
    data.alamat, 
    data.tanggal, 
    nomorFix, 
    data.perihal, 
    ""
  ];
  
  if(sheetName === "SURAT_MASUK") {
    rowData.push(data.paket);
  }
  
  rowData.push(data.linkFile || "");
  
  sheet.appendRow(rowData);
  sortSheetByNomorSurat(sheetName);
  return "Data berhasil ditambahkan dengan Nomor Otomatis: " + nomorFix;
}

function updateData(sheetName, id, data) {
  const sheet = getSs().getSheetByName(sheetName);
  const range = sheet.getDataRange();
  const values = range.getValues();
  
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][0]) === String(id)) {
      // Saat update, nomor surat (kolom F/6) biasanya tidak berubah otomatis 
      // agar tidak merusak urutan arsip lama
      let updateRow = [
        data.nomorNaskah, 
        data.alamat, 
        data.tanggal, 
        values[i][5], // Tetap gunakan nomor lama dari database
        data.perihal, 
        ""
      ];
      
      if(sheetName === "SURAT_MASUK") updateRow.push(data.paket);
      
      sheet.getRange(i + 1, 3, 1, updateRow.length).setValues([updateRow]);
      
      if(data.linkFile) {
        sheet.getRange(i + 1, sheet.getLastColumn()).setValue(data.linkFile);
      }
      
      sortSheetByNomorSurat(sheetName);
      return "Data berhasil diperbarui!";
    }
  }
}

function hapusData(sheetName, id) {
  const sheet = getSs().getSheetByName(sheetName);
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]) === String(id)) {
      sheet.deleteRow(i + 1);
      return "Data berhasil dihapus!";
    }
  }
}