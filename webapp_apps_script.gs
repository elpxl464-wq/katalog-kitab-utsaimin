/**
 * Google Apps Script Web App (Home Page Katalog Kitab)
 * Terintegrasi langsung dengan Google Sheets ("Semua Kitab") dan Google Drive ("gambar_kitab").
 *
 * Cara Deploy menjadi Web App (Home Page Online):
 * 1. Di Google Sheets, buka Ekstensi -> Apps Script.
 * 2. Buat file baru "+" -> Script, beri nama "WebApp", lalu tempel kode ini & Simpan (Ctrl+S).
 * 3. Klik tombol "Terapkan" (Deploy) -> "Deployment baru" (New deployment).
 * 4. Pilih jenis: "Aplikasi web" (Web app).
 *    - Jalankan sebagai (Execute as): Saya (Me)
 *    - Yang memiliki akses (Who has access): Siapa saja (Anyone) atau Hanya saya (Only myself)
 * 5. Klik "Terapkan" (Deploy), lalu buka URL Web App yang diberikan!
 */

function doGet() {
  return HtmlService.createHtmlOutput(getWebAppHtml_())
    .setTitle('Katalog Kitab Syaikh Ibnu Utsaimin')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function getSemuaKitabWeb() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('Semua Kitab') || ss.getSheets()[0];
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  const numCols = Math.min(8, sheet.getLastColumn());
  const values = sheet.getRange(2, 1, lastRow - 1, numCols).getValues();

  // Indeks folder gambar_kitab di Drive sebagai fallback jika kolom H belum terisi
  let driveMap = null;
  const getDriveUrl = (filename) => {
    if (!filename || filename === 'Tidak tersedia') return '';
    if (!driveMap) {
      driveMap = {};
      const folders = DriveApp.getFoldersByName('gambar_kitab');
      if (folders.hasNext()) {
        const files = folders.next().getFiles();
        while (files.hasNext()) {
          const f = files.next();
          driveMap[f.getName()] = f.getId();
        }
      }
    }
    const id = driveMap[filename];
    return id ? 'https://lh3.googleusercontent.com/d/' + id + '=w400' : '';
  };

  const list = [];
  for (let i = 0; i < values.length; i++) {
    const row = values[i];
    if (!row[0] || String(row[4]).indexOf('TOTAL') !== -1) continue;

    let imgUrl = '';
    if (numCols >= 8 && row[7] && typeof row[7].getContentUrl === 'function') {
      imgUrl = row[7].getContentUrl() || '';
    }
    if (!imgUrl && numCols >= 7) {
      imgUrl = getDriveUrl(String(row[6] || '').trim());
    }

    list.push({
      no: row[0],
      catAr: String(row[1] || ''),
      catId: String(row[2] || ''),
      title: String(row[4] || ''),
      price: Number(row[5] || 0),
      img: imgUrl,
    });
  }
  return list;
}

function getWebAppHtml_() {
  return `<!DOCTYPE html>
<html lang="id">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <style>
    :root { --bg:#f7f3ed; --surface:#fff; --soft:#f2ebe1; --primary:#4a3525; --text:#221a14; --muted:#6e6258; --border:#e2d8cb; --price:#1b5e20; }
    * { box-sizing:border-box; }
    body { margin:0; font-family:"Segoe UI",Tahoma,Arial,sans-serif; background:var(--bg); color:var(--text); }
    header { background:linear-gradient(135deg,#3b291c,#5a412e); color:#fff; padding:24px 16px; text-align:center; }
    header h1 { margin:0 0 6px; font-size:24px; }
    header p { margin:0; color:#e8ddd0; font-size:13px; }
    .container { max-width:1200px; margin:0 auto; padding:18px 16px 40px; }
    .controls { background:var(--surface); border:1px solid var(--border); border-radius:14px; padding:14px; margin-bottom:16px; position:sticky; top:8px; z-index:20; }
    .search-row { display:flex; gap:10px; flex-wrap:wrap; }
    .search-input { flex:1 1 260px; padding:10px 14px; border:1px solid var(--border); border-radius:10px; font-size:15px; }
    .sort-select { padding:10px 12px; border:1px solid var(--border); border-radius:10px; font-size:14px; background:#fdfbf8; }
    .cats { display:flex; gap:8px; flex-wrap:wrap; margin-top:10px; }
    .cat-btn { border:1px solid var(--border); background:var(--soft); padding:5px 11px; border-radius:999px; font-size:12px; cursor:pointer; }
    .cat-btn.active { background:var(--primary); color:#fff; border-color:var(--primary); }
    .stats { display:flex; justify-content:space-between; font-size:13px; color:var(--muted); margin:0 4px 12px; flex-wrap:wrap; gap:8px; }
    .grid { display:grid; grid-template-columns:repeat(auto-fill,minmax(230px,1fr)); gap:16px; }
    .card { background:var(--surface); border:1px solid var(--border); border-radius:12px; overflow:hidden; display:flex; flex-direction:column; }
    .thumb { height:210px; background:var(--soft); display:flex; align-items:center; justify-content:center; position:relative; cursor:pointer; }
    .thumb img { width:100%; height:100%; object-fit:contain; padding:8px; }
    .badge { position:absolute; top:8px; left:8px; background:rgba(74,53,37,.85); color:#fff; font-size:11px; padding:2px 7px; border-radius:6px; }
    .body { padding:12px 14px; display:flex; flex-direction:column; flex:1; gap:6px; }
    .cat { font-size:11px; color:var(--muted); display:flex; justify-content:space-between; gap:6px; }
    .title { font-size:16px; font-weight:700; direction:rtl; text-align:right; flex:1; }
    .price { font-size:16px; font-weight:700; color:var(--price); padding-top:8px; border-top:1px dashed var(--border); }
    .loading { text-align:center; padding:40px; color:var(--muted); }
    .modal { display:none; position:fixed; inset:0; background:rgba(0,0,0,.75); z-index:100; align-items:center; justify-content:center; padding:16px; }
    .modal.open { display:flex; }
    .modal-box { background:#fff; border-radius:12px; max-width:500px; width:100%; overflow:hidden; }
    .modal-img { background:var(--soft); max-height:65vh; display:flex; align-items:center; justify-content:center; padding:12px; }
    .modal-img img { max-width:100%; max-height:60vh; object-fit:contain; }
    .modal-info { padding:14px 16px; display:flex; justify-content:space-between; align-items:center; gap:12px; }
    .close-btn { background:var(--primary); color:#fff; border:none; padding:8px 14px; border-radius:8px; cursor:pointer; }
  </style>
</head>
<body>
  <header>
    <h1>📚 Katalog Kitab Syaikh Ibnu Utsaimin</h1>
    <p>مؤسسة الشيخ محمد بن صالح العثيمين الخيرية — Pencarian Harga (IDR) &amp; Gambar Sampul</p>
  </header>
  <main class="container">
    <section class="controls">
      <div class="search-row">
        <input id="q" class="search-input" type="search" placeholder="Cari judul kitab atau kategori..." />
        <select id="sort" class="sort-select">
          <option value="default">Urutan Asli</option>
          <option value="price-asc">Harga: Termurah</option>
          <option value="price-desc">Harga: Termahal</option>
        </select>
      </div>
      <div id="cats" class="cats"></div>
    </section>
    <div class="stats"><span id="count">Memuat data...</span><span id="sum"></span></div>
    <section id="grid" class="grid"><div class="loading" style="grid-column:1/-1;">Memuat katalog dari Google Sheets...</div></section>
  </main>
  <div id="modal" class="modal" onclick="if(event.target===this)closeModal()">
    <div class="modal-box">
      <div class="modal-img"><img id="mImg" src="" /></div>
      <div class="modal-info">
        <div><div id="mTitle" class="title"></div><div id="mPrice" style="color:var(--price);font-weight:700;margin-top:4px;"></div></div>
        <button class="close-btn" onclick="closeModal()">Tutup</button>
      </div>
    </div>
  </div>
  <script>
    let BOOKS = [], activeCat = 'ALL';
    const norm = s => String(s||'').toLowerCase().replace(/[\\u064B-\\u065F\\u0670]/g,'').replace(/[أإآ]/g,'ا').replace(/ى/g,'ي').replace(/ة/g,'ه').replace(/\\s+/g,' ').trim();
    const esc = s => String(s).replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));

    google.script.run.withSuccessHandler(data => {
      BOOKS = data || [];
      buildCats();
      render();
    }).getSemuaKitabWeb();

    function buildCats() {
      const bar = document.getElementById('cats');
      const map = new Map();
      BOOKS.forEach(b => map.set(b.catAr, (map.get(b.catAr)||0)+1));
      const add = (label, val, active) => {
        const btn = document.createElement('button');
        btn.className = 'cat-btn' + (active ? ' active' : '');
        btn.textContent = label;
        btn.onclick = () => { activeCat = val; document.querySelectorAll('.cat-btn').forEach(x=>x.classList.remove('active')); btn.classList.add('active'); render(); };
        bar.appendChild(btn);
      };
      add('Semua (' + BOOKS.length + ')', 'ALL', true);
      map.forEach((c, k) => add(k + ' (' + c + ')', k, false));
    }

    function render() {
      const q = norm(document.getElementById('q').value);
      const sort = document.getElementById('sort').value;
      let list = BOOKS.filter(b => (activeCat==='ALL' || b.catAr===activeCat) && (!q || norm(b.title+' '+b.catAr+' '+b.catId).includes(q)));
      if (sort==='price-asc') list = [...list].sort((a,b)=>a.price-b.price);
      if (sort==='price-desc') list = [...list].sort((a,b)=>b.price-a.price);
      document.getElementById('count').textContent = 'Menampilkan ' + list.length + ' dari ' + BOOKS.length + ' kitab';
      document.getElementById('sum').textContent = 'Total tampilan: Rp ' + list.reduce((a,b)=>a+b.price,0).toLocaleString('id-ID');
      const grid = document.getElementById('grid');
      if (!list.length) { grid.innerHTML = '<div class="loading" style="grid-column:1/-1;">Tidak ada kitab yang cocok.</div>'; return; }
      grid.innerHTML = list.map(b => '<article class="card"><div class="thumb" onclick="openModal(' + b.no + ')"><span class="badge">#' + b.no + '</span>' + (b.img ? '<img src="' + esc(b.img) + '" loading="lazy">' : '<span style="font-size:12px;color:#888">Gambar belum tersedia</span>') + '</div><div class="body"><div class="cat"><span>' + esc(b.catId) + '</span><span dir="rtl">' + esc(b.catAr) + '</span></div><div class="title">' + esc(b.title) + '</div><div class="price">Rp ' + b.price.toLocaleString('id-ID') + '</div></div></article>').join('');
    }
    function openModal(no) {
      const b = BOOKS.find(x=>x.no===no); if (!b || !b.img) return;
      document.getElementById('mImg').src = b.img;
      document.getElementById('mTitle').textContent = b.title;
      document.getElementById('mPrice').textContent = 'Rp ' + b.price.toLocaleString('id-ID');
      document.getElementById('modal').classList.add('open');
    }
    function closeModal() { document.getElementById('modal').classList.remove('open'); }
    document.getElementById('q').addEventListener('input', render);
    document.getElementById('sort').addEventListener('change', render);
  </script>
</body>
</html>`;
}
