// 1. Menampilkan halaman Web App
function doGet() {
  return HtmlService.createTemplateFromFile('index')
    .evaluate()
    .setTitle('Sistem Data Warga RT')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

// 2. Helper untuk menyisipkan file HTML terpisah (CSS & JS)
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

// 3. Mengambil semua data warga dari Google Sheet
function getDataWarga() {
  const ss    = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('DataWarga') || ss.getSheets()[0];
  const values = sheet.getDataRange().getValues();

  if (values.length <= 1) return [];

  const headers = values.shift();

  return values.map(row => {
    let obj = {};
    headers.forEach((header, index) => {
      obj[header] = row[index] instanceof Date
        ? Utilities.formatDate(row[index], Session.getScriptTimeZone(), 'dd/MM/yyyy')
        : row[index];
    });
    return obj;
  });
}

// 4. Menambah Data Warga Baru
function tambahWarga(formObject) {
  const ss    = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('DataWarga') || ss.getSheets()[0];

  // Buat header otomatis jika sheet kosong
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(['Tanggal', 'NIK', 'Nama Lengkap', 'No HP', 'Alamat', 'Status']);
  }

  sheet.appendRow([
    new Date(),
    formObject.nik,
    formObject.nama,
    formObject.noHp,
    formObject.alamat,
    formObject.status || 'Aktif'
  ]);

  return { status: 'success', message: 'Data warga berhasil disimpan!' };
}

// 5. Edit Data Warga
function editWargaData(formObject) {
  const ss     = SpreadsheetApp.getActiveSpreadsheet();
  const sheet  = ss.getSheetByName('DataWarga') || ss.getSheets()[0];
  const rowNum = Number(formObject.rowNum);

  sheet.getRange(rowNum, 2).setValue(formObject.nik);
  sheet.getRange(rowNum, 3).setValue(formObject.nama);
  sheet.getRange(rowNum, 4).setValue(formObject.noHp);
  sheet.getRange(rowNum, 5).setValue(formObject.alamat);
  sheet.getRange(rowNum, 6).setValue(formObject.status || 'Aktif');

  return { status: 'success', message: 'Data warga berhasil diperbarui!' };
}

// 6. Hapus Data Warga
function hapusWarga(rowNum) {
  const ss    = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('DataWarga') || ss.getSheets()[0];
  sheet.deleteRow(Number(rowNum));
  return { status: 'success', message: 'Data warga berhasil dihapus!' };
}
