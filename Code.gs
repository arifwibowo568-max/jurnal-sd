const KOLOM = ['ID','Hari/Tanggal','Kelas','Mata Pelajaran','Tujuan Pembelajaran','Materi Pembelajaran','Foto Materi','Kegiatan Pembelajaran','Keterangan'];

function doGet() {
  lembar_();
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Jurnal Mengajar SD')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function lembar_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName('Jurnal');
  if (!sh) { sh = ss.insertSheet('Jurnal'); sh.appendRow(KOLOM); }
  return sh;
}

function ambilJurnal() {
  return lembar_().getDataRange().getDisplayValues().slice(1).slice(-15).reverse();
}

function simpanJurnal(d) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const foto = String(d.foto || '');
    if (foto.length > 49000) throw new Error('Foto terlalu besar');
    const baris = [Utilities.getUuid(), d.tanggal, d.kelas, d.mapel, d.tujuan, d.materi, foto, d.kegiatan, d.keterangan]
      .map(v => /^[=+\-@]/.test(String(v)) ? "'" + v : v); // cegah dibaca sebagai rumus
    const sh = lembar_();
    sh.getRange(sh.getLastRow() + 1, 1, 1, baris.length).setValues([baris]);
    return ambilJurnal();
  } finally { lock.releaseLock(); }
}
