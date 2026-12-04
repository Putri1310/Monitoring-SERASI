// Tampilan web monitoring. Membaca sheet Rekap, tidak memanggil API saat halaman dibuka.

// Tempel URL aplikasi web (berakhiran /exec) di antara tanda kutip
const URL_WEB = '';

// JALANKAN SEKALI sebelum menerapkan Web App
function siapkanWeb() {
  PropertiesService.getScriptProperties()
    .setProperty('SHEET_ID', SpreadsheetApp.getActiveSpreadsheet().getId());
  // memastikan izin pemicu sudah diberikan
  ScriptApp.getProjectTriggers();
  console.log('Siap. Lanjutkan dengan Terapkan > Deployment baru.');
}

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Monitoring BPS NTT')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function sedangDitarik_() {
  const p = JSON.parse(PropertiesService.getScriptProperties().getProperty('PROGRES') || 'null');
  const menunggu = ScriptApp.getProjectTriggers()
    .some(t => t.getHandlerFunction() === 'perbaruiDariWeb');
  return menunggu || Boolean(p && Date.now() - p.mulai < 60 * 60000);
}

function ambilRekap() {
  const id = PropertiesService.getScriptProperties().getProperty('SHEET_ID');
  if (!id) throw new Error('Jalankan fungsi siapkanWeb terlebih dahulu.');
  const lembar = SpreadsheetApp.openById(id).getSheetByName('Rekap');
  if (!lembar) throw new Error('Sheet Rekap belum ada. Jalankan tarikData.');
  const nilai = lembar.getRange(2, 2, WILAYAH.length + 2, JUDUL.length).getDisplayValues();
  return { waktu: nilai[0][0], judul: nilai[1], baris: nilai.slice(2), proses: sedangDitarik_() };
}

// Tombol "Perbarui data": penarikan dijalankan di belakang layar
function mintaPembaruan() {
  const kunci = LockService.getScriptLock();
  kunci.waitLock(5000);
  try {
    if (!sedangDitarik_()) {
      ScriptApp.newTrigger('perbaruiDariWeb').timeBased().after(1000).create();
    }
  } finally {
    kunci.releaseLock();
  }
}

function perbaruiDariWeb() {
  hapusPemicu_('perbaruiDariWeb');
  tarikData();
}

// Menu Buka Dashboard: membuka halaman penuh di tab baru
function bukaDashboard() {
  PropertiesService.getScriptProperties()
    .setProperty('SHEET_ID', SpreadsheetApp.getActiveSpreadsheet().getId());
  const ui = SpreadsheetApp.getUi();
  if (!/^https:\/\/script\.google\.com\/.+\/exec$/.test(URL_WEB)) {
    ui.alert('URL_WEB di file Web.gs belum diisi. Terapkan sebagai Aplikasi web, ' +
      'lalu tempel URL yang berakhiran /exec.');
    return;
  }
  const halaman = HtmlService.createHtmlOutput(
    '<div style="font-family:Arial;text-align:center;padding-top:20px">' +
    '<a href="' + URL_WEB + '" target="_blank" onclick="setTimeout(google.script.host.close,300)" ' +
    'style="background:#2a78d6;color:#fff;padding:12px 24px;border-radius:8px;' +
    'text-decoration:none;font-weight:bold">Buka dashboard layar penuh</a></div>')
    .setWidth(360).setHeight(100);
  ui.showModalDialog(halaman, 'Monitoring BPS NTT');
}
