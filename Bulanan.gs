// Riwayat update per hari. Mencatat data baru dari API ke sheet "Riwayat Update",
// lalu dibaca oleh halaman "Per Bulan" di dashboard.

// [nama, model API, bahasa, ada tanggal?, selalu periksa semua halaman?]
const JENIS_CATAT = [
  ['Publikasi', 'publication', 'ind', true, false],
  ['BRS (Indonesia)', 'pressrelease', 'ind', true, false],
  ['BRS (Inggris)', 'pressrelease', 'eng', true, false],
  ['Berita Kegiatan', 'news', 'ind', true, false],
  ['Link Tabel Statis', 'statictable', 'ind', true, true],
  ['Tabel Dinamis', 'var', 'ind', false, true],
  ['Infografis', 'infographic', 'ind', false, true]
];
const LEMBAR_RIWAYAT = 'Riwayat Update';
const HAL_AWAL = 10;   // pengisian awal jenis bertanggal: 10 halaman terbaru (100 data) per wilayah
const HAL_BARU = 3;    // pembaruan harian: 3 halaman terbaru (30 data) per wilayah
const BATAS_CATAT = 4 * 60000;

// JALANKAN SEKALI: memasang pencatatan harian lalu langsung memulai pencatatan pertama
function siapkanBulanan() {
  PropertiesService.getScriptProperties()
    .setProperty('SHEET_ID', SpreadsheetApp.getActiveSpreadsheet().getId());
  hapusPemicu_('catatUpdate');
  ScriptApp.newTrigger('catatUpdate').timeBased().everyDays(1)
    .atHour(JAM_TARIK).nearMinute(30).inTimezone('Asia/Makassar').create();
  catatUpdate();
}

function lembarRiwayat_(buku) {
  let l = buku.getSheetByName(LEMBAR_RIWAYAT);
  if (!l) {
    l = buku.insertSheet(LEMBAR_RIWAYAT);
    l.getRange('A:H').setNumberFormat('@'); // semua teks, agar tanggal dan judul tidak diubah Sheets
    l.getRange(1, 1, 1, 8).setValues([['Tanggal', 'Sumber', 'Terdeteksi', 'Kode', 'Wilayah', 'Jenis', 'Judul', 'Kunci']])
      .setFontWeight('bold');
    l.setFrozenRows(1);
  }
  return l;
}

function hariIni_() {
  return Utilities.formatDate(new Date(), 'Asia/Makassar', 'yyyy-MM-dd');
}

// Memulai pencatatan baru (dipanggil otomatis setiap pagi)
function catatUpdate() {
  const p = PropertiesService.getScriptProperties();
  const lama = JSON.parse(p.getProperty('CATAT') || 'null');
  if (lama && Date.now() - lama.mulai < 2 * 3600000) {
    console.log('Pencatatan sebelumnya masih berjalan.');
    return;
  }
  p.setProperty('CATAT', JSON.stringify({ mulai: Date.now(), i: 0, gagal: [] }));
  lanjutCatat();
}

function ambilDaftar_(j, kode, awal) {
  // Publikasi, BRS, dan Berita terurut dari yang terbaru, jadi cukup halaman awal.
  // Tabel Statis, Tabel Dinamis, dan Infografis diperiksa seluruh halaman agar tidak ada yang terlewat.
  const batas = j[4] ? 9999 : (awal ? HAL_AWAL : HAL_BARU);
  const pertama = ambilHalaman_(j[1], j[2], kode, 1);
  let isi = pertama.isi || [];
  for (let h = 2; h <= Math.min(pertama.pages, batas); h++) {
    Utilities.sleep(250);
    isi = isi.concat(ambilHalaman_(j[1], j[2], kode, h).isi || []);
  }
  return isi;
}

function lanjutCatat() {
  hapusPemicu_('lanjutCatat');
  const p = PropertiesService.getScriptProperties();
  const st = JSON.parse(p.getProperty('CATAT') || 'null');
  if (!st) return;
  const batas = Date.now() + BATAS_CATAT;
  const l = lembarRiwayat_(SpreadsheetApp.getActiveSpreadsheet());
  const ada = {};
  const n = l.getLastRow();
  if (n > 1) l.getRange(2, 8, n - 1, 1).getValues().forEach(r => ada[r[0]] = true);
  const awalSelesai = JSON.parse(p.getProperty('CATAT_AWAL') || '{}');
  const tugas = [];
  WILAYAH.forEach(w => JENIS_CATAT.forEach(j => tugas.push([w, j])));

  const idnya = x => String(x.pub_id || x.brs_id || x.news_id || x.table_id || x.var_id ||
    x.inf_id || x.id || x.title || '');
  const tgl = x => {
    const t = String(x.rl_date || x.updt_date || x.date || '').slice(0, 10);
    return /^\d{4}-\d{2}-\d{2}$/.test(t) ? t : '';
  };
  const hari = hariIni_();
  const baris = [];

  while (st.i < tugas.length && Date.now() < batas) {
    const w = tugas[st.i][0], j = tugas[st.i][1];
    const kt = w[0] + '|' + j[0];
    const awal = !awalSelesai[kt];
    try {
      ambilDaftar_(j, w[0], awal).forEach(x => {
        const kunci = kt + '|' + idnya(x);
        if (ada[kunci]) return;
        ada[kunci] = true;
        const t = tgl(x);
        // jenis tanpa tanggal: isian pertama hanya dijadikan acuan ("Awal"), tidak ditampilkan
        const sumber = t ? 'Rilis' : (awal ? 'Awal' : 'Terdeteksi');
        baris.push([t || hari, sumber, hari, w[0], w[1], j[0], String(x.title || ''), kunci]);
      });
      awalSelesai[kt] = 1;
    } catch (e) {
      st.gagal.push(kt + ': ' + String(e.message).replace(/\/key\/[^\/\s]+/g, '/key/***'));
    }
    st.i++;
  }

  if (baris.length) l.getRange(l.getLastRow() + 1, 1, baris.length, 8).setValues(baris);
  p.setProperty('CATAT_AWAL', JSON.stringify(awalSelesai));
  st.baru = (st.baru || 0) + baris.length;

  if (st.i < tugas.length) {
    p.setProperty('CATAT', JSON.stringify(st));
    ScriptApp.newTrigger('lanjutCatat').timeBased().after(60000).create();
    console.log('Pencatatan berlanjut otomatis (' + st.i + '/' + tugas.length + ').');
    return;
  }
  p.setProperty('CATAT_SELESAI', Utilities.formatDate(new Date(), 'Asia/Makassar', 'dd/MM/yyyy HH.mm') + ' WITA');
  p.deleteProperty('CATAT');
  console.log('Selesai. Baris baru: ' + st.baru + ' | gagal: ' + st.gagal.length);
  st.gagal.slice(0, 10).forEach(g => console.log('GAGAL ' + g));
}

// Diagnosis: melihat kolom dan tanggal yang dikirim API untuk tiap jenis (Sumba Barat dan Sumba Timur)
function cekTanggal() {
  [['5301', 'Sumba Barat'], ['5302', 'Sumba Timur']].forEach(w => {
    JENIS_CATAT.forEach(j => {
      const h = ambilHalaman_(j[1], j[2], w[0], 1);
      const isi = h.isi || [];
      const x = isi[0];
      console.log(w[1] + ' | ' + j[0] + ' | total ' + h.total + ' | kolom: ' + (x ? Object.keys(x).join(',') : '-') +
        ' | 3 tanggal teratas: ' + isi.slice(0, 3).map(y => y.rl_date || y.updt_date || y.date || '(kosong)').join(', '));
    });
  });
}

// Dibaca halaman Per Bulan
function ambilBulan(tahun, bulan) {
  const id = PropertiesService.getScriptProperties().getProperty('SHEET_ID');
  if (!id) throw new Error('Jalankan siapkanBulanan terlebih dahulu.');
  const l = SpreadsheetApp.openById(id).getSheetByName(LEMBAR_RIWAYAT);
  const p = PropertiesService.getScriptProperties();
  const hasil = {
    ada: Boolean(l && l.getLastRow() > 1),
    wilayah: WILAYAH.map(w => w[1]),
    jenis: JENIS_CATAT.map(j => j[0]),
    hari: new Date(tahun, bulan, 0).getDate(),
    baris: [],
    selesai: p.getProperty('CATAT_SELESAI') || '',
    proses: Boolean(p.getProperty('CATAT'))
  };
  hasil.terbaru = [];
  if (!hasil.ada) return hasil;
  const awal = tahun + '-' + ('0' + bulan).slice(-2);
  const hariIni = hariIni_();
  const sah = l.getRange(2, 1, l.getLastRow() - 1, 7).getDisplayValues()
    .map((r, i) => [r, i]).filter(x => x[0][1] !== 'Awal');
  hasil.baris = sah.filter(x => x[0][0].slice(0, 7) === awal)
    .map(x => [Number(x[0][0].slice(8, 10)), x[0][4], x[0][5], x[0][6], x[0][1]]);
  // 5 data terbaru secara keseluruhan, ditambah 5 terbaru untuk tiap jenis data
  // (urut tanggal, lalu yang paling akhir tercatat)
  const urut = sah.filter(x => x[0][0] <= hariIni)
    .sort((a, b) => b[0][0].localeCompare(a[0][0]) || b[1] - a[1]);
  const hitung = {};
  urut.forEach((x, i) => {
    const j = x[0][5];
    hitung[j] = (hitung[j] || 0) + 1;
    if (i < 5 || hitung[j] <= 5) hasil.terbaru.push([x[0][0], x[0][4], x[0][5], x[0][6], x[0][1]]);
  });
  return hasil;
}

// Diagnosis: memeriksa data yang dikirim ke halaman Per Bulan
function cekTerbaru() {
  const n = new Date();
  const d = ambilBulan(n.getFullYear(), n.getMonth() + 1);
  console.log('Riwayat ada: ' + d.ada + ' | baris bulan ini: ' + d.baris.length + ' | data terbaru: ' + d.terbaru.length);
  d.terbaru.slice(0, 5).forEach(x => console.log(x.join(' | ')));
}
