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

  const rawHeaders = values.shift();

  // Normalisasi header: trim spasi & lowercase untuk mapping
  const headerMap = {};
  rawHeaders.forEach((h, i) => {
    const key = h.toString().trim().toLowerCase();
    headerMap[key] = i;
  });

  // Fungsi ambil nilai dari baris berdasarkan kemungkinan nama kolom
  function getCol(row, ...candidates) {
    for (const c of candidates) {
      const idx = headerMap[c.toLowerCase()];
      if (idx !== undefined && row[idx] !== '' && row[idx] !== null && row[idx] !== undefined) {
        const val = row[idx];
        return val instanceof Date
          ? Utilities.formatDate(val, Session.getScriptTimeZone(), 'dd/MM/yyyy')
          : val;
      }
    }
    return '';
  }

  return values.map(row => ({
    'NIK'          : getCol(row, 'NIK', 'nik', 'no nik', 'nomor nik'),
    'Nama Lengkap' : getCol(row, 'Nama Lengkap', 'nama lengkap', 'nama', 'name', 'full name'),
    'No HP'        : getCol(row, 'No HP', 'no hp', 'nohp', 'no. hp', 'hp', 'telepon', 'no telepon', 'whatsapp'),
    'Alamat'       : getCol(row, 'Alamat', 'alamat', 'address', 'no rumah'),
    'Status'       : getCol(row, 'Status', 'status') || 'Aktif',
    'Tanggal'      : getCol(row, 'Tanggal', 'tanggal', 'date', 'tgl'),
  }));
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
