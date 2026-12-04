// Monitoring BPS NTT - Google Apps Script
// Kunci API disimpan di Setelan Project > Properti Skrip, nama: BPS_KEY

const WILAYAH = [
  ['5301','Sumba Barat'], ['5302','Sumba Timur'], ['5303','Kupang'],
  ['5304','Timor Tengah Selatan'], ['5305','Timor Tengah Utara'], ['5306','Belu'],
  ['5307','Alor'], ['5308','Lembata'], ['5309','Flores Timur'], ['5310','Sikka'],
  ['5311','Ende'], ['5312','Ngada'], ['5313','Manggarai'], ['5314','Rote Ndao'],
  ['5315','Manggarai Barat'], ['5316','Sumba Tengah'], ['5317','Sumba Barat Daya'],
  ['5318','Nagekeo'], ['5319','Manggarai Timur'], ['5320','Sabu Raijua'],
  ['5321','Malaka'], ['5371','K. Kupang']
];

// [judul kolom, model API, bahasa]
const PRODUK = [
  ['Publikasi', 'publication', 'ind'],
  ['BRS (Indonesia)', 'pressrelease', 'ind'],
  ['BRS (Inggris)', 'pressrelease', 'eng'],
  ['Berita Kegiatan', 'news', 'ind'],
  ['Link Tabel Statis', 'statictable', 'ind'],
  ['Tabel Dinamis', 'var', 'ind']
];

// Kode kategori infografis (cocok dengan contoh; bisa diperiksa lewat cekKategori)
// Kode di luar daftar ini masuk ke "Infografis Lainnya".
const KATEGORI = { '1': 0, '2': 1, '3': 2 }; // 0=Sosial, 1=Ekonomi, 2=Pertanian

const JUDUL = [''].concat(PRODUK.map(p => p[0]), [
  'Infografis Sosial Kependudukan', 'Infografis Ekonomi Perdagangan',
  'Infografis Pertanian Pertambangan', 'Infografis Lainnya', 'Total'
]);

// BRS: API tidak memuat seluruh arsip. Karena itu dipakai angka rekap 01/11/2026
// sebagai angka awal [Indonesia, Inggris], lalu ditambah rilis baru dari API.
const TANGGAL_AWAL = '2026-11-01';
const BRS_AWAL = {
  '5301': [57, 46],
  '5302': [100, 54],
  '5303': [293, 288],
  '5304': [421, 370],
  '5305': [249, 54],
  '5306': [52, 49],
  '5307': [66, 35],
  '5308': [98, 71],
  '5309': [256, 111],
  '5310': [120, 55],
  '5311': [118, 71],
  '5312': [381, 106],
  '5313': [25, 3],
  '5314': [338, 331],
  '5315': [288, 62],
  '5316': [10, 4],
  '5317': [122, 40],
  '5318': [294, 66],
  '5319': [175, 119],
  '5320': [51, 49],
  '5321': [71, 72],
  '5371': [327, 250]
};
const BATAS_WAKTU = 4 * 60000;  // berhenti sebelum batas 6 menit, lalu disambung otomatis
const MAKS_PUTARAN = 20;
const JAM_TARIK = 7;            // jam mulai penarikan harian (WITA)
const JEDA_BUKA = 10;           // menit minimal antar penarikan saat file dibuka
let batasAkhir = Infinity;
let idTarik = '';

function urlList_(model, lang, domain, page, tahun) {
  const key = PropertiesService.getScriptProperties().getProperty('BPS_KEY');
  if (!key) throw new Error('Properti Skrip BPS_KEY belum diisi.');
  return 'https://webapi.bps.go.id/v1/api/list/model/' + model + '/lang/' + lang +
    '/domain/' + domain + (tahun ? '/year/' + tahun : '') + '/page/' + page +
    '/key/' + encodeURIComponent(key.trim()) + '/';
}

function baca_(respons) {
  const kode = respons.getResponseCode();
  if (kode !== 200) throw new Error('HTTP ' + kode);
  const json = JSON.parse(respons.getContentText());
  if (json.status !== 'OK') throw new Error(json.message || 'Status API bukan OK');
  if (json['data-availability'] !== 'available') return { total: 0, pages: 0, isi: [] };
  const info = json.data[0];
  return { total: Number(info.total), pages: Number(info.pages), isi: json.data[1] };
}

// Hasil yang sudah berhasil disimpan sementara, sehingga percobaan ulang hanya mengambil yang gagal
function kunciCache_(url) {
  return Utilities.base64Encode(
    Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, awalan_(url) + url));
}

// BRS tahun-tahun lama jarang berubah: dipakai ulang sampai 6 jam agar penarikan lebih cepat.
// Selain itu selalu diambil baru pada setiap penarikan.
function awalan_(url) {
  const t = url.match(/\/year\/(\d+)\//);
  const tahunIni = Number(Utilities.formatDate(new Date(), 'Asia/Makassar', 'yyyy'));
  return t && Number(t[1]) < tahunIni - 1 ? 'lama' : idTarik;
}

// Mengambil banyak alamat, 3 sekaligus; yang gagal dicoba ulang dengan jeda makin lama
function ambilBanyak_(daftarUrl) {
  const hasil = [];
  const cache = CacheService.getScriptCache();
  const antre = [];
  daftarUrl.forEach((url, no) => {
    const ada = cache.get(kunciCache_(url));
    if (ada) hasil[no] = JSON.parse(ada);
    else antre.push({ url: url, no: no });
  });
  for (let i = 0; i < antre.length; i += 3) {
    if (Date.now() > batasAkhir) throw new Error('WAKTU');
    let sisa = antre.slice(i, i + 3);
    for (let coba = 1; sisa.length; coba++) {
      const gagal = [];
      let pesan = '';
      try {
        UrlFetchApp.fetchAll(sisa.map(s => ({ url: s.url, muteHttpExceptions: true })))
          .forEach((r, j) => {
            try {
              const h = baca_(r);
              // yang disimpan hanya yang diperlukan
              h.isi = (h.isi || []).map(x => ({ category: x.category, title: x.title, rl_date: x.rl_date }));
              hasil[sisa[j].no] = h;
              cache.put(kunciCache_(sisa[j].url), JSON.stringify(h), 21600);
            } catch (e) { pesan = e.message; gagal.push(sisa[j]); }
          });
      } catch (e) {
        pesan = e.message;
        gagal.push(...sisa);
      }
      sisa = gagal;
      if (sisa.length) {
        // kunci disensor agar tidak tercatat di log
        if (coba >= 4) throw new Error(String(pesan).replace(/\/key\/[^\/\s]+/g, '/key/***'));
        Utilities.sleep(coba * 3000);
      }
    }
    Utilities.sleep(500);
  }
  return hasil;
}

function jumlah_(model, lang, domain) {
  return ambilBanyak_([urlList_(model, lang, domain, 1)])[0].total;
}

function jumlahBrs_(lang, domain) {
  const tahunIni = Number(Utilities.formatDate(new Date(), 'Asia/Makassar', 'yyyy'));
  let baru = 0;
  for (let t = Number(TANGGAL_AWAL.slice(0, 4)); t <= tahunIni; t++) {
    const pertama = ambilBanyak_([urlList_('pressrelease', lang, domain, 1, t)])[0];
    const daftar = [];
    for (let p = 2; p <= pertama.pages; p++) daftar.push(urlList_('pressrelease', lang, domain, p, t));
    const isi = ambilBanyak_(daftar).reduce((a, h) => a.concat(h.isi), pertama.isi);
    if (isi.length !== pertama.total) throw new Error('Daftar BRS tidak lengkap');
    baru += isi.filter(x => String(x.rl_date).slice(0, 10) > TANGGAL_AWAL).length;
  }
  return BRS_AWAL[domain][lang === 'ind' ? 0 : 1] + baru;
}

function semuaInfografis_(domain) {
  const pertama = ambilBanyak_([urlList_('infographic', 'ind', domain, 1)])[0];
  const daftar = [];
  for (let p = 2; p <= pertama.pages; p++) daftar.push(urlList_('infographic', 'ind', domain, p));
  const isi = ambilBanyak_(daftar).reduce((a, h) => a.concat(h.isi), pertama.isi);
  if (isi.length !== pertama.total) throw new Error('Jumlah infografis tidak lengkap');
  return isi;
}

function hitungInfografis_(domain) {
  const hitung = [0, 0, 0, 0];
  semuaInfografis_(domain).forEach(item => {
    const i = KATEGORI[String(item.category)];
    hitung[i === undefined ? 3 : i]++;
  });
  return hitung.concat(hitung.reduce((a, b) => a + b, 0));
}

// Dipanggil otomatis saat spreadsheet dibuka
function saatDibuka() {
  const properti = PropertiesService.getScriptProperties();
  const buku = SpreadsheetApp.getActiveSpreadsheet();
  const progres = JSON.parse(properti.getProperty('PROGRES') || 'null');
  if (progres && Date.now() - progres.mulai < 60 * 60000) {
    buku.toast('Data sedang diperbarui, mohon tunggu.', 'Monitoring BPS', 10);
    return;
  }
  const terakhir = Number(properti.getProperty('SELESAI') || 0);
  if (Date.now() - terakhir < JEDA_BUKA * 60000) return;
  buku.toast('Memperbarui data. Tabel berubah setelah selesai.', 'Monitoring BPS', 15);
  tarikData();
}

// JALANKAN SEKALI: memasang pembaruan otomatis lalu langsung menarik data
function mulai() {
  pasangJadwal();
  hapusPemicu_('saatDibuka');
  ScriptApp.newTrigger('saatDibuka')
    .forSpreadsheet(SpreadsheetApp.getActiveSpreadsheet()).onOpen().create();
  tarikData();
}

// Memulai penarikan baru (dipanggil otomatis setiap pagi)
function tarikData() {
  PropertiesService.getScriptProperties()
    .setProperty('PROGRES', JSON.stringify({ mulai: Date.now(), putaran: 0, data: {} }));
  lanjutkan();
}

// Dipanggil otomatis bila penarikan perlu disambung. Hanya kolom yang belum berhasil yang diambil.
function lanjutkan() {
  const kunci = LockService.getScriptLock();
  if (!kunci.tryLock(1000)) return;
  try {
    hapusPemicu_('lanjutkan');
    const properti = PropertiesService.getScriptProperties();
    const simpanan = properti.getProperty('PROGRES');
    if (!simpanan) return;
    const progres = JSON.parse(simpanan);
    batasAkhir = Date.now() + BATAS_WAKTU;
    idTarik = String(progres.mulai);
    // pemicu cadangan, kalau eksekusi terhenti di tengah jalan
    ScriptApp.newTrigger('lanjutkan').timeBased().after(7 * 60000).create();
    let lengkap = true;
    let habisWaktu = false;

    WILAYAH.forEach(w => {
      const domain = w[0];
      const sel = progres.data[domain] || (progres.data[domain] = [null, null, null, null, null, null, null]);
      sel.forEach((nilai, k) => {
        if (nilai !== null) return;
        if (habisWaktu || Date.now() > batasAkhir) { habisWaktu = true; lengkap = false; return; }
        try {
          if (k === 6) sel[k] = hitungInfografis_(domain);
          else if (PRODUK[k][1] === 'pressrelease') sel[k] = jumlahBrs_(PRODUK[k][2], domain);
          else sel[k] = jumlah_(PRODUK[k][1], PRODUK[k][2], domain);
          properti.setProperty('PROGRES', JSON.stringify(progres));
        } catch (e) {
          lengkap = false;
          if (e.message === 'WAKTU') { habisWaktu = true; return; }
          progres.pesan = progres.pesan || {};
          progres.pesan[domain + '_' + k] = e.message;
          console.log(w[1] + ' ' + (k === 6 ? 'Infografis' : PRODUK[k][0]) + ': ' + e.message);
        }
      });
    });

    hapusPemicu_('lanjutkan');
    progres.putaran++;
    if (!lengkap && progres.putaran < MAKS_PUTARAN) {
      properti.setProperty('PROGRES', JSON.stringify(progres));
      ScriptApp.newTrigger('lanjutkan').timeBased().after(60000).create();
      console.log('Belum lengkap, disambung otomatis sekitar 1 menit lagi.');
      return;
    }

    const hasil = WILAYAH.map(w => {
      const sel = progres.data[w[0]];
      return [w[1]].concat(
        sel.slice(0, 6).map(v => v === null ? 'GAGAL' : v),
        sel[6] || ['GAGAL', 'GAGAL', 'GAGAL', 'GAGAL', 'GAGAL']);
    });
    const waktu = new Date(progres.mulai);
    const judul = 'Kondisi ' + Utilities.formatDate(waktu, 'Asia/Makassar', 'dd/MM/yyyy') +
      ' Pukul ' + Utilities.formatDate(waktu, 'Asia/Makassar', 'HH.mm') + ' WITA';
    const buku = SpreadsheetApp.getActiveSpreadsheet();
    tulisTabel_(buku.getSheetByName('Rekap') || buku.insertSheet('Rekap'), judul, hasil);
    // arahkan kursor ke sel GAGAL untuk melihat penyebabnya
    const lembar = buku.getSheetByName('Rekap');
    WILAYAH.forEach((w, i) => {
      progres.data[w[0]].forEach((v, k) => {
        if (v !== null) return;
        lembar.getRange(i + 4, k + 3).setNote(
          (progres.pesan || {})[w[0] + '_' + k] || 'Belum sempat diambil');
      });
    });
    properti.setProperty('SELESAI', String(Date.now()));
    properti.deleteProperty('PROGRES');
    console.log('Selesai. Sheet Rekap sudah diperbarui.');
  } finally {
    kunci.releaseLock();
  }
}

function hapusPemicu_(nama) {
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === nama)
    .forEach(t => ScriptApp.deleteTrigger(t));
}

// Tabel dimulai di sel B2, mengikuti contoh
function tulisTabel_(lembar, judul, hasil) {
  const n = JUDUL.length;
  lembar.clear();
  lembar.clearNotes();
  lembar.getRange(1, 1, hasil.length + 3, n + 1)
    .setFontFamily('Arial').setFontSize(10).setVerticalAlignment('bottom');
  lembar.getRange(2, 2).setValue(judul).setFontWeight('bold');

  lembar.getRange(3, 2, 1, n).setValues([JUDUL])
    .setFontWeight('bold').setWrap(true).setBackground('#FFD966')
    .setHorizontalAlignment('center').setVerticalAlignment('middle');

  lembar.getRange(4, 2, hasil.length, n).setValues(hasil);
  lembar.getRange(4, 3, hasil.length, n - 1).setNumberFormat('0').setHorizontalAlignment('right');

  lembar.getRange(3, 2, hasil.length + 1, n).setBorder(
    true, true, true, true, true, true, '#000000', SpreadsheetApp.BorderStyle.SOLID_MEDIUM);

  [28, 130, 114, 89, 90, 89, 90, 89, 105, 91, 89, 91, 124]
    .forEach((lebar, i) => lembar.setColumnWidth(i + 1, lebar));
  lembar.setRowHeight(3, 48);
  lembar.getRange(3, 3, 1, 1).offset(0, 1, 1, 2)
    .setNote('Angka awal rekap 01/11/2026 ditambah rilis baru dari API.');
}

// Jalankan sekali: melihat kode kategori infografis beserta contoh judulnya
function cekKategori() {
  const contoh = {};
  semuaInfografis_('5301').forEach(item => {
    const k = String(item.category);
    contoh[k] = contoh[k] || [];
    if (contoh[k].length < 5) contoh[k].push(item.title);
  });
  console.log(JSON.stringify(contoh, null, 2));
}

// Memasang jadwal harian (sudah dipanggil oleh mulai)
function pasangJadwal() {
  hapusPemicu_('tarikData');
  ScriptApp.newTrigger('tarikData').timeBased().everyDays(1)
    .atHour(JAM_TARIK).nearMinute(0).inTimezone('Asia/Makassar').create();
  console.log('Jadwal harian terpasang, sekitar pukul ' + JAM_TARIK + '.00 WITA.');
}

// Diagnosis BRS Sumba Barat: menampilkan jawaban asli API (tanpa kunci)
function cekBRS() {
  ['ind', 'eng'].forEach(lang => {
    ['', 2024, 2025, 2026].forEach(tahun => {
      const r = UrlFetchApp.fetch(urlList_('pressrelease', lang, '5301', 1, tahun),
        { muteHttpExceptions: true });
      let isi = r.getContentText();
      try {
        const j = JSON.parse(isi);
        isi = JSON.stringify({
          status: j.status, ketersediaan: j['data-availability'], pesan: j.message,
          info: j.data && j.data[0],
          contoh: j.data && j.data[1] && j.data[1].slice(0, 2).map(x => [x.rl_date, x.title])
        });
      } catch (e) {}
      const key = PropertiesService.getScriptProperties().getProperty('BPS_KEY').trim();
      console.log(lang + ' tahun=' + (tahun || 'tanpa') + ' HTTP ' + r.getResponseCode() +
        ' ' + isi.split(key).join('***').slice(0, 600));
    });
  });
}
