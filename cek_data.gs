// Cek daftar data dari API. Setiap jenis data punya sheet sendiri.
// Pilih menu Monitoring BPS; ganti wilayah di B1, lalu klik menunya lagi.

// nama: [model API, bahasa, kategori infografis]
const JENIS_CEK = {
  'Publikasi': ['publication', 'ind'],
  'BRS (Indonesia)': ['pressrelease', 'ind'],
  'BRS (Inggris)': ['pressrelease', 'eng'],
  'Berita Kegiatan': ['news', 'ind'],
  'Link Tabel Statis': ['statictable', 'ind'],
  'Tabel Dinamis': ['var', 'ind'],
  'Infografis Sosial Kependudukan': ['infographic', 'ind', 0],
  'Infografis Ekonomi Perdagangan': ['infographic', 'ind', 1],
  'Infografis Pertanian Pertambangan': ['infographic', 'ind', 2],
  'Infografis Lainnya': ['infographic', 'ind', 3]
};

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Monitoring BPS')
    .addItem('Buka Dashboard', 'bukaDashboard')
    .addSeparator()
    .addItem('Cek Publikasi', 'cekPublikasi')
    .addItem('Cek BRS (Indonesia)', 'cekBrsIndonesia')
    .addItem('Cek BRS (Inggris)', 'cekBrsInggris')
    .addItem('Cek Berita Kegiatan', 'cekBerita')
    .addItem('Cek Link Tabel Statis', 'cekTabelStatis')
    .addItem('Cek Tabel Dinamis', 'cekTabelDinamis')
    .addItem('Cek Infografis Sosial Kependudukan', 'cekInfografisSosial')
    .addItem('Cek Infografis Ekonomi Perdagangan', 'cekInfografisEkonomi')
    .addItem('Cek Infografis Pertanian Pertambangan', 'cekInfografisPertanian')
    .addItem('Cek Infografis Lainnya', 'cekInfografisLainnya')
    .addToUi();
}

// Saat wilayah diganti, hasil lama dihapus agar tidak tertukar
function onEdit(e) {
  const lembar = e.range.getSheet();
  if (lembar.getName().indexOf('Cek ') !== 0 || e.range.getA1Notation() !== 'B1') return;
  lembar.getRange(2, 1, Math.max(lembar.getMaxRows() - 1, 1), 5).clearContent();
  lembar.getRange('A2').setValue(
    'Wilayah diganti. Klik menu Monitoring BPS > ' + lembar.getName() + ' untuk mengambil data.');
}

function cekPublikasi() { cek_('Publikasi'); }
function cekBrsIndonesia() { cek_('BRS (Indonesia)'); }
function cekBrsInggris() { cek_('BRS (Inggris)'); }
function cekBerita() { cek_('Berita Kegiatan'); }
function cekTabelStatis() { cek_('Link Tabel Statis'); }
function cekTabelDinamis() { cek_('Tabel Dinamis'); }
function cekInfografisSosial() { cek_('Infografis Sosial Kependudukan'); }
function cekInfografisEkonomi() { cek_('Infografis Ekonomi Perdagangan'); }
function cekInfografisPertanian() { cek_('Infografis Pertanian Pertambangan'); }
function cekInfografisLainnya() { cek_('Infografis Lainnya'); }

function pasangPilihan_(sel, daftar) {
  if (daftar.indexOf(sel.getValue()) === -1) sel.setValue(daftar[0]);
  sel.setBackground('#FFD966').setDataValidation(SpreadsheetApp.newDataValidation()
    .requireValueInList(daftar, true).setAllowInvalid(false).build());
  return sel.getValue();
}

// Mengambil satu halaman; bila gagal dicoba ulang sampai 4 kali
function ambilHalaman_(model, bahasa, kode, halaman, tahun) {
  for (let coba = 1; ; coba++) {
    try {
      return baca_(UrlFetchApp.fetch(
        urlList_(model, bahasa, kode, halaman, tahun), { muteHttpExceptions: true }));
    } catch (e) {
      // kunci disensor agar tidak tampil di pesan error
      if (coba >= 4) throw new Error(String(e.message).replace(/\/key\/[^\/\s]+/g, '/key/***'));
      Utilities.sleep(coba * 3000);
    }
  }
}

// Membandingkan jumlah dari API dengan angka di sheet Rekap
function banding_(buku, jenis, wilayah, jumlah) {
  const rekap = buku.getSheetByName('Rekap');
  const baris = WILAYAH.map(w => w[1]).indexOf(wilayah) + 4;
  const kolom = Object.keys(JENIS_CEK).indexOf(jenis) + 3;
  const nilai = rekap ? rekap.getRange(baris, kolom).getValue() : '';
  if (typeof nilai !== 'number') return ' | angka Rekap belum tersedia';
  const selisih = jumlah - nilai;
  return ' | di Rekap: ' + nilai + ' | ' +
    (selisih === 0 ? 'SESUAI' : 'SELISIH ' + (selisih > 0 ? '+' : '') + selisih);
}

function cek_(jenis) {
  const buku = SpreadsheetApp.getActiveSpreadsheet();
  const namaLembar = 'Cek ' + jenis;
  const lembar = buku.getSheetByName(namaLembar) || buku.insertSheet(namaLembar);
  lembar.getRange('A1').setValue('Wilayah:').setFontWeight('bold');
  const wilayah = pasangPilihan_(lembar.getRange('B1'), WILAYAH.map(w => w[1]));
  const kode = WILAYAH.filter(w => w[1] === wilayah)[0][0];
  const [model, bahasa, kategori] = JENIS_CEK[jenis];

  lembar.getRange('C1:D1').clear().clearDataValidations();
  buku.setActiveSheet(lembar);
  // hapus hasil lama supaya tidak tertukar
  lembar.getRange(2, 1, Math.max(lembar.getMaxRows() - 1, 1), 5).clearContent();
  buku.toast('Mengambil ' + jenis + ' ' + wilayah + '...', 'Monitoring BPS', 30);

  const ambil = p => ambilHalaman_(model, bahasa, kode, p);
  const pertama = ambil(1);
  let isi = pertama.isi || [];
  for (let p = 2; p <= pertama.pages; p++) {
    Utilities.sleep(300);
    isi = isi.concat(ambil(p).isi);
  }
  const terambil = isi.length;

  // BRS diperiksa juga tahun demi tahun sejak 2000; rilis yang belum ada ditambahkan
  if (model === 'pressrelease') {
    const ada = {};
    isi.forEach(x => ada[x.brs_id] = true);
    const tahunIni = Number(Utilities.formatDate(new Date(), 'Asia/Makassar', 'yyyy'));
    for (let t = 2000; t <= tahunIni; t++) {
      for (let p = 1, hal = 1; p <= hal; p++) {
        const h = ambilHalaman_(model, bahasa, kode, p, t);
        hal = h.pages;
        (h.isi || []).forEach(x => {
          if (!ada[x.brs_id]) { ada[x.brs_id] = true; isi.push(x); }
        });
        Utilities.sleep(300);
      }
    }
  }
  if (model === 'infographic') {
    isi = isi.filter(x => {
      const i = KATEGORI[String(x.category)];
      return (i === undefined ? 3 : i) === kategori;
    });
  }

  const idnya = x => x.pub_id || x.brs_id || x.news_id || x.table_id || x.var_id || x.inf_id || '';
  const tanggal = x => x.rl_date || x.updt_date || x.date || '';
  const kali = {};
  isi.forEach(x => kali[idnya(x)] = (kali[idnya(x)] || 0) + 1);
  const baris = isi
    .sort((a, b) => String(tanggal(b)).localeCompare(String(tanggal(a))))
    .map((x, i) => [i + 1, tanggal(x), x.title, idnya(x),
      idnya(x) !== '' && kali[idnya(x)] > 1 ? 'GANDA' : '']);

  lembar.getRange(3, 1, 1, 5)
    .setValues([['No', 'Tanggal', 'Judul', 'ID', 'Keterangan']]).setFontWeight('bold');
  if (baris.length) lembar.getRange(4, 1, baris.length, 5).setValues(baris);

  [70, 100, 720, 90, 100].forEach((lebar, i) => lembar.setColumnWidth(i + 1, lebar));
  lembar.setFrozenRows(3);
  const tahun = isi.map(x => String(tanggal(x)).slice(0, 4)).filter(t => t).sort();
  const rentang = tahun.length ? ' | tahun ' + tahun[0] + '-' + tahun[tahun.length - 1] : '';
  const waktu = Utilities.formatDate(new Date(), 'Asia/Makassar', 'dd/MM/yyyy HH.mm') + ' WITA';
  const ringkas = jenis.toUpperCase() + ' | ' + wilayah + ' | jumlah menurut API: ' + isi.length +
    banding_(buku, jenis, wilayah, isi.length) + rentang + ' | diambil ' + waktu +
    (terambil === pertama.total ? '' : ' | PERINGATAN: daftar tidak lengkap');
  lembar.getRange('A2').setValue(ringkas);
  if (model === 'pressrelease') {
    lembar.getRange('A4').offset(baris.length, 0).setValue(
      'Catatan: daftar ini hanya berisi BRS yang dikirim API. Angka BRS di Rekap = rekap ' +
      '01/11/2026 + rilis baru, sehingga bisa berbeda.');
  }
  console.log(ringkas);
}
