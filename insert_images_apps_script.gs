/**
 * Skrip Google Apps Script untuk memasukkan gambar kitab dari folder Google Drive "gambar_kitab"
 * ke dalam sel di Google Sheets (sheet "Semua Kitab").
 *
 * Cara pakai:
 * 1. Unggah folder "gambar_kitab" dan file "daftar_harga_kitab_utsaimin_lengkap.xlsx" ke Google Drive.
 * 2. Buka file Excel tersebut di Google Drive -> klik kanan -> Buka dengan -> Google Sheets.
 *    (Disarankan: File -> Simpan sebagai Google Sheets agar menjadi format native Google Sheets).
 * 3. Di Google Sheets, buka menu: Ekstensi -> Apps Script.
 * 4. Hapus kode bawaan, tempel seluruh kode ini, lalu klik Simpan (Ctrl+S).
 * 5. Pilih fungsi "masukkanGambarDariDrive" lalu klik Jalankan (Run).
 * 6. Berikan izin akses Google Drive & Google Sheets saat diminta.
 */

function masukkanGambarDariDrive() {
  const NAMA_FOLDER = 'gambar_kitab';
  const NAMA_SHEET = 'Semua Kitab';
  const KOLOM_NAMA_FILE = 7; // Kolom G: "Nama File Gambar"
  const KOLOM_GAMBAR = 8;    // Kolom H: "Gambar"
  const TINGGI_BARIS = 90;   // Tinggi baris dalam piksel
  const LEBAR_KOLOM = 120;   // Lebar kolom gambar dalam piksel

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(NAMA_SHEET) || ss.getSheets()[0];

  // Cari folder gambar_kitab di Google Drive
  const folders = DriveApp.getFoldersByName(NAMA_FOLDER);
  if (!folders.hasNext()) {
    throw new Error('Folder "' + NAMA_FOLDER + '" tidak ditemukan di Google Drive Anda.');
  }
  const folder = folders.next();

  // Indeks semua file gambar di dalam folder berdasarkan nama file
  const fileMap = {};
  const files = folder.getFiles();
  while (files.hasNext()) {
    const file = files.next();
    fileMap[file.getName()] = file;
  }

  // Siapkan header kolom H ("Gambar")
  const headerCell = sheet.getRange(1, KOLOM_GAMBAR);
  if (!headerCell.getValue()) {
    headerCell.setValue('Gambar');
    headerCell.setFontWeight('bold');
    headerCell.setHorizontalAlignment('center');
    headerCell.setVerticalAlignment('middle');
    headerCell.setBackground('#4A3525');
    headerCell.setFontColor('#FFFFFF');
  }
  sheet.setColumnWidth(KOLOM_GAMBAR, LEBAR_KOLOM);

  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return;

  const filenames = sheet.getRange(2, KOLOM_NAMA_FILE, lastRow - 1, 1).getValues();
  const existingImages = sheet.getRange(2, KOLOM_GAMBAR, lastRow - 1, 1).getValues();

  let berhasil = 0;
  let dilewati = 0;
  const tidakDitemukan = [];

  for (let i = 0; i < filenames.length; i++) {
    const rowNum = i + 2;
    const filename = String(filenames[i][0] || '').trim();

    // Lewati baris kosong, baris TOTAL, atau yang tidak punya file gambar
    if (!filename || filename === 'Tidak tersedia') {
      dilewati++;
      continue;
    }

    // Lewati jika sel gambar sudah terisi (aman dijalankan ulang jika sempat terhenti)
    if (existingImages[i][0]) {
      dilewati++;
      continue;
    }

    const file = fileMap[filename];
    if (!file) {
      tidakDitemukan.push('Baris ' + rowNum + ': ' + filename);
      continue;
    }

    // Pastikan file bisa dibaca oleh perender gambar Google Sheets
    if (file.getSharingAccess() !== DriveApp.Access.ANYONE_WITH_LINK) {
      file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    }

    // Gunakan URL thumbnail Google Drive agar cepat dimuat & tidak melebihi batas ukuran
    const imageUrl = 'https://lh3.googleusercontent.com/d/' + file.getId() + '=w300';
    const cellImage = SpreadsheetApp.newCellImage()
      .setSourceUrl(imageUrl)
      .setAltTextTitle(filename)
      .build();

    const targetCell = sheet.getRange(rowNum, KOLOM_GAMBAR);
    targetCell.setValue(cellImage);
    targetCell.setHorizontalAlignment('center');
    targetCell.setVerticalAlignment('middle');
    sheet.setRowHeight(rowNum, TINGGI_BARIS);

    berhasil++;

    // Flush berkala setiap 20 baris
    if (berhasil % 20 === 0) {
      SpreadsheetApp.flush();
    }
  }

  SpreadsheetApp.flush();

  Logger.log('Selesai! Berhasil dimasukkan: ' + berhasil + ', Dilewati: ' + dilewati);
  if (tidakDitemukan.length > 0) {
    Logger.log('File tidak ditemukan di folder Drive:\n' + tidakDitemukan.join('\n'));
  }
}
