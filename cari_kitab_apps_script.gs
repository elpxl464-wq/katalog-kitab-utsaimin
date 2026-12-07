/**
 * Skrip Google Apps Script untuk mencari Harga Kitab & Gambarnya di Google Sheets.
 *
 * Fitur:
 * 1. Menu kustom "📚 Katalog Kitab" di Google Sheets.
 * 2. Sheet "Cari Kitab": ketik kata kunci di sel B2, hasil (judul, kategori, harga, gambar)
 *    otomatis muncul di bawahnya (mendukung pencarian huruf Arab tanpa harakat/hamzah).
 * 3. Sidebar Pencarian Interaktif: cari kitab secara cepat di panel kanan Google Sheets.
 *
 * Cara pasang:
 * 1. Di Google Sheets, buka menu: Ekstensi -> Apps Script.
 * 2. Tambahkan file skrip baru (klik "+" di samping "Files" -> Script), beri nama "CariKitab",
 *    lalu tempel seluruh kode ini dan klik Simpan (Ctrl+S).
 * 3. Muat ulang (Refresh) halaman Google Sheets Anda.
 * 4. Akan muncul menu baru "📚 Katalog Kitab" di barisan menu atas.
 */

const NAMA_SHEET_DATA = 'Semua Kitab';
const NAMA_SHEET_CARI = 'Cari Kitab';
const NAMA_FOLDER_GAMBAR = 'gambar_kitab';

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('📚 Katalog Kitab')
    .addItem('🔍 Cari Kitab (Panel Samping)', 'bukaSidebarPencarian')
    .addItem('📄 Buat / Reset Sheet "Cari Kitab"', 'siapkanSheetCari')
    .addToUi();
}

/**
 * Normalisasi teks Arab agar pencarian lebih fleksibel
 * (mengabaikan harakat, menyamakan أ/إ/آ -> ا, ى -> ي, ة -> ه).
 */
function normalisasiTeks_(teks) {
  return String(teks || '')
    .toLowerCase()
    .replace(/[\u064B-\u065F\u0670]/g, '')
    .replace(/[أإآ]/g, 'ا')
    .replace(/ى/g, 'ي')
    .replace(/ة/g, 'ه')
    .replace(/\s+/g, ' ')
    .trim();
}

/**
 * Membuat atau mereset sheet "Cari Kitab".
 */
function siapkanSheetCari() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(NAMA_SHEET_CARI);
  if (!sheet) {
    sheet = ss.insertSheet(NAMA_SHEET_CARI, 0);
  } else {
    sheet.clear();
  }

  sheet.getRange('A1').setValue('PENCARIAN HARGA & GAMBAR KITAB')
    .setFontWeight('bold').setFontSize(13).setFontColor('#4A3525');

  sheet.getRange('A2').setValue('Kata Kunci:')
    .setFontWeight('bold').setBackground('#F3ECE4').setVerticalAlignment('middle');

  sheet.getRange('B2').setValue('')
    .setBackground('#FFFDF9')
    .setBorder(true, true, true, true, false, false, '#4A3525', SpreadsheetApp.BorderStyle.SOLID)
    .setVerticalAlignment('middle')
    .setNote('Ketik judul kitab atau kategori (Arab/Indonesia), lalu tekan Enter.');

  sheet.getRange('C2').setValue('⬅️ Ketik judul/kata kunci di sel B2 lalu tekan Enter')
    .setFontColor('#666666').setFontStyle('italic').setVerticalAlignment('middle');

  const headers = [['No', 'Kategori (Arab)', 'Kategori (Indonesia)', 'Judul Kitab', 'Harga (IDR)', 'Gambar']];
  sheet.getRange('A4:F4').setValues(headers)
    .setFontWeight('bold')
    .setBackground('#4A3525')
    .setFontColor('#FFFFFF')
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle');

  sheet.setRowHeight(2, 30);
  sheet.setRowHeight(4, 28);
  sheet.setColumnWidth(1, 60);
  sheet.setColumnWidth(2, 160);
  sheet.setColumnWidth(3, 190);
  sheet.setColumnWidth(4, 340);
  sheet.setColumnWidth(5, 130);
  sheet.setColumnWidth(6, 120);

  ss.setActiveSheet(sheet);
  sheet.setActiveSelection('B2');
}

/**
 * Otomatis mencari saat sel B2 di sheet "Cari Kitab" diubah.
 */
function onEdit(e) {
  if (!e || !e.range) return;
  const sheet = e.range.getSheet();
  if (sheet.getName() !== NAMA_SHEET_CARI) return;
  if (e.range.getA1Notation() !== 'B2') return;

  jalankanPencarianDiSheet_(sheet, String(e.value || ''));
}

function jalankanPencarianDiSheet_(cariSheet, kataKunci) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const dataSheet = ss.getSheetByName(NAMA_SHEET_DATA);
  if (!dataSheet) return;

  const lastCariRow = cariSheet.getLastRow();
  if (lastCariRow >= 5) {
    cariSheet.getRange(5, 1, lastCariRow - 4, 6).clearContent().clearFormat();
  }

  const query = normalisasiTeks_(kataKunci);
  if (!query) return;

  const lastDataRow = dataSheet.getLastRow();
  if (lastDataRow < 2) return;

  // Kolom A..H di "Semua Kitab":
  // 0:No, 1:Kategori(Arab), 2:Kategori(ID), 3:No.Kat, 4:Judul, 5:Harga, 6:Nama File, 7:Gambar
  const numCols = Math.min(8, dataSheet.getLastColumn());
  const values = dataSheet.getRange(2, 1, lastDataRow - 1, numCols).getValues();

  const hasilRows = [];
  const gambarCells = [];

  for (let i = 0; i < values.length; i++) {
    const row = values[i];
    if (!row[0] || String(row[4]).indexOf('TOTAL') !== -1) continue;

    const gabungan = normalisasiTeks_(row[1] + ' ' + row[2] + ' ' + row[4]);
    if (gabungan.indexOf(query) !== -1) {
      hasilRows.push([row[0], row[1], row[2], row[4], row[5], '']);
      gambarCells.push(numCols >= 8 ? row[7] : '');
    }
  }

  if (hasilRows.length === 0) {
    cariSheet.getRange('A5').setValue('Tidak ada kitab yang cocok dengan kata kunci "' + kataKunci + '".')
      .setFontStyle('italic').setFontColor('#888888');
    return;
  }

  const outRange = cariSheet.getRange(5, 1, hasilRows.length, 6);
  outRange.setValues(hasilRows);
  outRange.setBorder(true, true, true, true, true, true, '#D0C7BC', SpreadsheetApp.BorderStyle.SOLID);
  outRange.setVerticalAlignment('middle');

  // Format kolom
  cariSheet.getRange(5, 1, hasilRows.length, 1).setHorizontalAlignment('center');
  cariSheet.getRange(5, 2, hasilRows.length, 1).setHorizontalAlignment('right');
  cariSheet.getRange(5, 4, hasilRows.length, 1).setHorizontalAlignment('right').setWrap(true);
  cariSheet.getRange(5, 5, hasilRows.length, 1).setNumberFormat('#,##0').setHorizontalAlignment('right');
  cariSheet.getRange(5, 6, hasilRows.length, 1).setHorizontalAlignment('center');

  // Salin CellImage ke kolom F dan atur tinggi baris
  for (let j = 0; j < gambarCells.length; j++) {
    const r = 5 + j;
    if (gambarCells[j]) {
      cariSheet.getRange(r, 6).setValue(gambarCells[j]);
      cariSheet.setRowHeight(r, 90);
    } else {
      cariSheet.getRange(r, 6).setValue('-');
      cariSheet.setRowHeight(r, 28);
    }
  }
}

/**
 * Membuka panel samping (Sidebar) untuk pencarian interaktif.
 */
function bukaSidebarPencarian() {
  const html = HtmlService.createHtmlOutput(`
    <!DOCTYPE html>
    <html>
      <head>
        <base target="_top">
        <style>
          body { font-family: Arial, sans-serif; padding: 12px; margin: 0; background: #faf8f5; color: #222; }
          h3 { margin: 0 0 10px; color: #4A3525; font-size: 16px; }
          .search-box { display: flex; gap: 6px; margin-bottom: 12px; }
          input { flex: 1; padding: 8px 10px; border: 1px solid #c5b8a8; border-radius: 6px; font-size: 14px; }
          button { padding: 8px 12px; background: #4A3525; color: #fff; border: none; border-radius: 6px; cursor: pointer; font-weight: bold; }
          button:hover { background: #634832; }
          .info { font-size: 12px; color: #666; margin-bottom: 10px; }
          .card { background: #fff; border: 1px solid #e2d9ce; border-radius: 8px; padding: 10px; margin-bottom: 10px; display: flex; gap: 10px; align-items: flex-start; }
          .card img { width: 64px; height: 86px; object-fit: cover; border-radius: 4px; border: 1px solid #eee; flex-shrink: 0; background: #f3ece4; }
          .meta { flex: 1; min-width: 0; }
          .title { font-weight: bold; font-size: 14px; direction: rtl; text-align: right; margin-bottom: 4px; }
          .cat { font-size: 11px; color: #666; margin-bottom: 4px; }
          .price { font-weight: bold; color: #1b5e20; font-size: 13px; }
        </style>
      </head>
      <body>
        <h3>🔍 Cari Harga & Gambar Kitab</h3>
        <div class="search-box">
          <input id="q" type="text" placeholder="Ketik judul / kategori..." onkeydown="if(event.key==='Enter')cari()">
          <button onclick="cari()">Cari</button>
        </div>
        <div id="info" class="info">Ketik kata kunci (Arab atau Indonesia), lalu klik Cari.</div>
        <div id="hasil"></div>

        <script>
          function cari() {
            const q = document.getElementById('q').value.trim();
            document.getElementById('info').textContent = 'Mencari...';
            document.getElementById('hasil').innerHTML = '';
            google.script.run
              .withSuccessHandler(renderHasil)
              .withFailureHandler(err => {
                document.getElementById('info').textContent = 'Error: ' + err.message;
              })
              .cariKitabUntukSidebar(q);
          }

          function renderHasil(res) {
            const info = document.getElementById('info');
            const container = document.getElementById('hasil');
            info.textContent = 'Ditemukan ' + res.length + ' kitab' + (res.length >= 30 ? ' (menampilkan 30 teratas)' : '');
            if (res.length === 0) {
              container.innerHTML = '<p style="color:#888;font-size:13px;">Tidak ada hasil yang cocok.</p>';
              return;
            }
            container.innerHTML = res.map(item => \`
              <div class="card">
                \${item.imageUrl ? '<img src="' + item.imageUrl + '" alt="cover">' : '<div style="width:64px;height:86px;background:#eee;border-radius:4px;display:flex;align-items:center;justify-content:center;font-size:10px;color:#888;">No Img</div>'}
                <div class="meta">
                  <div class="title">\${escapeHtml(item.judul)}</div>
                  <div class="cat">\${escapeHtml(item.kategoriId)} (\${escapeHtml(item.kategoriAr)})</div>
                  <div class="price">Rp \${Number(item.harga).toLocaleString('id-ID')}</div>
                </div>
              </div>
            \`).join('');
          }

          function escapeHtml(s) {
            return String(s).replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
          }
        </script>
      </body>
    </html>
  `).setTitle('Pencarian Kitab');

  SpreadsheetApp.getUi().showSidebar(html);
}

/**
 * Fungsi backend untuk Sidebar Pencarian.
 */
function cariKitabUntukSidebar(kataKunci) {
  const query = normalisasiTeks_(kataKunci);
  if (!query) return [];

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(NAMA_SHEET_DATA);
  if (!sheet) throw new Error('Sheet "' + NAMA_SHEET_DATA + '" tidak ditemukan.');

  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  const numCols = Math.min(8, sheet.getLastColumn());
  const values = sheet.getRange(2, 1, lastRow - 1, numCols).getValues();

  // Siapkan fallback peta file dari Drive jika kolom H belum terisi
  let driveMap = null;
  const getDriveThumbUrl = (filename) => {
    if (!filename || filename === 'Tidak tersedia') return '';
    if (!driveMap) {
      driveMap = {};
      const folders = DriveApp.getFoldersByName(NAMA_FOLDER_GAMBAR);
      if (folders.hasNext()) {
        const files = folders.next().getFiles();
        while (files.hasNext()) {
          const f = files.next();
          driveMap[f.getName()] = f.getId();
        }
      }
    }
    const id = driveMap[filename];
    return id ? 'https://lh3.googleusercontent.com/d/' + id + '=w300' : '';
  };

  const results = [];
  for (let i = 0; i < values.length; i++) {
    const row = values[i];
    if (!row[0] || String(row[4]).indexOf('TOTAL') !== -1) continue;

    const gabungan = normalisasiTeks_(row[1] + ' ' + row[2] + ' ' + row[4]);
    if (gabungan.indexOf(query) !== -1) {
      let imageUrl = '';
      if (numCols >= 8 && row[7] && typeof row[7].getContentUrl === 'function') {
        imageUrl = row[7].getContentUrl() || '';
      }
      if (!imageUrl && numCols >= 7) {
        imageUrl = getDriveThumbUrl(String(row[6] || '').trim());
      }

      results.push({
        no: row[0],
        kategoriAr: row[1],
        kategoriId: row[2],
        judul: row[4],
        harga: row[5],
        imageUrl: imageUrl,
      });

      if (results.length >= 30) break;
    }
  }
  return results;
}
