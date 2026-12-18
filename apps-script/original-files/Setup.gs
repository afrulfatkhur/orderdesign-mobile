/**
 * ==========================================================================
 *  APPS ORDERAN — Setup.gs  (Tahap 2: MVP Google Sheets)
 * ==========================================================================
 *  Cara pakai:
 *   1. Buka spreadsheet → Extensions → Apps Script → tempel seluruh file ini.
 *   2. Project Settings (ikon gerigi) → Time zone = (GMT+07:00) Asia/Jakarta.
 *   3. Pilih fungsi `setup` → Run → beri izin akses.
 *   4. (Opsional) jalankan `isiDataContoh` untuk menguji perhitungan.
 *
 *  Fungsi utama:
 *   setup()              Membuat/memperbarui semua sheet, formula, dropdown,
 *                        dashboard, trigger. TIDAK menghapus data input.
 *   isiDataContoh()      Mengisi data uji (hanya jika Orderan & Pelanggan kosong).
 *   kosongkanData()      Mengosongkan semua kolom input (dengan konfirmasi).
 *   refreshFilterLists() Menyegarkan daftar filter (setelah menambah pelanggan
 *                        atau jenis desain baru).
 *   onEditInstalled(e)   Trigger: ID otomatis, nilai default, cap waktu, log.
 *   nextId_()            Pembuat ID unik (LockService + counter di Pengaturan).
 *
 *  Aturan emas: relasi antar-sheet memakai ID, bukan nomor baris.
 *  Kolom abu-abu = dihitung otomatis; jangan diketik manual.
 *  Jangan hapus baris: gunakan Status Data "Diarsipkan" atau Status "Void".
 */

// ============================== KONFIGURASI ==============================
const OM = 2000, PM = 3000, CM = 1000, DM = 3000, IM = 1000; // baris maks. formula
const W = { CHAR: '#2B2B2B', GOLD: '#C9A227', BG: '#F5F5F3', CALC: '#EFEFEA', LGOLD: '#EADFB0',
            GREEN: '#2E9E5B', ORANGE: '#F28C28', RED: '#D64541' };
const RP = '"Rp"#,##0;[Red]-"Rp"#,##0';
const TGL = 'dd/MM/yyyy';
const BULAN = ['Januari','Februari','Maret','April','Mei','Juni','Juli','Agustus','September','Oktober','November','Desember'];
const SHEET_ORDER = ['Dashboard','Orderan','Pelanggan','Pembayaran','DetailOrder','Invoice','CetakInvoice','Piutang','Validasi','Pengaturan','ActivityLogs'];

const LISTS = {
  statusKerja: ['Belum Dikerjakan','Sedang Dikerjakan','Menunggu Konfirmasi','Revisi','Selesai','Dibatalkan'],
  prioritas: ['Rendah','Normal','Tinggi','Urgent'],
  jenisDesain: ['Logo','Jersey','Poster','Banner / Spanduk','Konten Sosial Media','Kemasan','Undangan','Lainnya'],
  metode: ['Transfer Bank','QRIS','E-Wallet','Tunai','Lainnya'],
  statusPelanggan: ['Aktif','Nonaktif'],
  statusItem: ['Belum Dikerjakan','Sedang Dikerjakan','Selesai','Dibatalkan'],
  jenisBayar: ['Pembayaran','Refund','Koreksi'],
  statusTrx: ['Valid','Void'],
  statusData: ['Aktif','Diarsipkan']
};

const HEAD = {
  Pelanggan: ['ID Pelanggan','Nama Pelanggan','Nomor WhatsApp','Tanggal Bergabung','Catatan','Total Order','Total Nilai Order','Total Pembayaran','Total Piutang','Status Pelanggan'],
  Orderan: ['ID Order','Tanggal Order','ID Pelanggan','Nama Pelanggan','Nama / Judul Proyek','Jenis Desain','Deskripsi Brief','Harga Order','Deadline','Status Pengerjaan','Prioritas','Catatan Internal','Tanggal Selesai','Deadline Pembayaran','Biaya Pembatalan','Tanggal Dibatalkan','Status Data','Total Tagihan','Total Pembayaran','Sisa Piutang','Status Pembayaran','Jatuh Tempo Bayar','Terlambat Kerja','Bulan Order','Tahun Order','Tanggal Update Terakhir'],
  DetailOrder: ['ID Detail','ID Order','Nama Item','Jumlah','Harga Satuan','Subtotal','Status Item','Catatan'],
  Pembayaran: ['ID Pembayaran','ID Order','Tanggal Pembayaran','Nominal','Metode Pembayaran','Keterangan','Referensi Transaksi','Jenis','Status','Baris Order (bantu)','Nama Pelanggan','Jenis Desain','Status Pengerjaan','Status Pembayaran Order','Status Data Order','Tahun Bayar','Bulan Bayar','Nilai Bersih'],
  Invoice: ['ID Invoice','ID Order','Tanggal Invoice','Total Tagihan','Total Dibayar','Sisa Tagihan','Status Invoice','Link Invoice','Catatan'],
  ActivityLogs: ['Waktu','Pengguna','Aksi','Entitas','ID Entitas','Nilai Lama','Nilai Baru','Keterangan']
};
const CALC = {
  Pelanggan: [6,7,8,9],
  Orderan: [4,18,19,20,21,22,23,24,25,26],
  DetailOrder: [6],
  Pembayaran: [10,11,12,13,14,15,16,17,18],
  Invoice: [4,5,6,7]
};
const MAXR = { Pelanggan: CM, Orderan: OM, DetailOrder: DM, Pembayaran: PM, Invoice: IM };
const WIDTH = {
  Pelanggan: [100,180,130,110,200,90,130,130,130,110],
  Orderan: [120,100,100,170,200,130,220,120,100,150,90,200,100,110,110,110,100,120,120,120,150,90,90,80,80,140],
  DetailOrder: [100,120,200,70,120,120,120,200],
  Pembayaran: [110,120,110,120,130,200,130,110,80,90,170,130,150,140,100,80,80,120],
  Invoice: [110,120,110,130,130,130,120,220,200],
  ActivityLogs: [140,170,100,110,130,180,180,260]
};
const FORMATS = {
  Pelanggan: { 3: '@', 4: TGL, 6: '0', 7: RP, 8: RP, 9: RP },
  Orderan: { 2: TGL, 8: RP, 9: TGL, 13: TGL, 14: TGL, 15: RP, 16: TGL, 18: RP, 19: RP, 20: RP, 24: '0', 25: '0', 26: 'dd/MM/yyyy HH:mm' },
  DetailOrder: { 4: '0', 5: RP, 6: RP },
  Pembayaran: { 3: TGL, 4: RP, 16: '0', 17: '0', 18: RP },
  Invoice: { 3: TGL, 4: RP, 5: RP, 6: RP },
  ActivityLogs: { 1: 'dd/MM/yyyy HH:mm:ss' }
};
const INPUT_COLS = {
  Pelanggan: [1,2,3,4,5,10],
  Orderan: [1,2,3,5,6,7,8,9,10,11,12,13,14,15,16,17,26],
  DetailOrder: [1,2,3,4,5,7,8],
  Pembayaran: [1,2,3,4,5,6,7,8,9],
  Invoice: [1,2,3,8,9]
};

// Pembantu rentang (baris 2..maks) untuk formula
const rO = c => `Orderan!$${c}$2:$${c}$${OM}`;
const rP = c => `Pembayaran!$${c}$2:$${c}$${PM}`;
const rPl = c => `Pelanggan!$${c}$2:$${c}$${CM}`;
const rD = c => `DetailOrder!$${c}$2:$${c}$${DM}`;

// ================================ MENU ===================================
function onOpen() {
  SpreadsheetApp.getUi().createMenu('Apps Orderan')
    .addItem('Inisialisasi / Perbarui Struktur', 'setup_')
    .addItem('Isi Data Contoh', 'isiDataContoh_')
        .addSeparator()
    .addItem('Segarkan Daftar Filter', 'refreshFilterLists')
    .addItem('Buka Sheet Validasi', 'bukaValidasi_')
    .addItem('Ekspor Invoice ke PDF', 'eksporInvoicePdf_')
    .addItem('Diagnosa Error Sel', 'diagnosa_')
    .addToUi();
}
function bukaValidasi_() { const s = SpreadsheetApp.getActive().getSheetByName('Validasi'); if (s) s.activate(); }
function refreshFilterLists() { refreshFilterLists_(SpreadsheetApp.getActive()); toast_('Daftar filter diperbarui.'); }

// ================================ SETUP ==================================
function setup_() {
  const ss = SpreadsheetApp.getActive();
  try { ss.setSpreadsheetTimeZone('Asia/Jakarta'); } catch (e) {}
  // Rumus HARUS ditulis saat locale = en_US (pemisah argumen koma). Jika locale lain
  // (mis. Indonesia memakai titik-koma), semua rumus jadi #ERROR!.
  if (ss.getSpreadsheetLocale() !== 'en_US') {
    ss.setSpreadsheetLocale('en_US');
    SpreadsheetApp.flush();
    alert_('Locale spreadsheet diubah ke en_US agar rumus terbaca benar.\n\nJalankan setup SEKALI LAGI.\n(Jika error berlanjut: File → Settings → Locale → United States, lalu jalankan setup.)');
    return;
  }
  SHEET_ORDER.forEach(n => ensureSheet_(ss, n));
  const s1 = ss.getSheetByName('Sheet1');
  if (s1 && s1.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(s1);

  toast_('Menyiapkan sheet data…');
  buildPengaturan_(ss);
  ['Pelanggan','Orderan','DetailOrder','Pembayaran','Invoice','ActivityLogs'].forEach(n => buildTable_(ss, n));
  fillAll_(ss, 'Pelanggan', {
    6: `=IF($A2="","",COUNTIFS(${rO('C')},$A2,${rO('J')},"<>Dibatalkan",${rO('Q')},"<>Diarsipkan"))`,
    7: `=IF($A2="","",SUMIFS(${rO('R')},${rO('C')},$A2,${rO('J')},"<>Dibatalkan",${rO('Q')},"<>Diarsipkan"))`,
    8: `=IF($A2="","",SUMIFS(${rO('S')},${rO('C')},$A2,${rO('Q')},"<>Diarsipkan"))`,
    9: `=IF($A2="","",SUMIFS(${rO('T')},${rO('C')},$A2,${rO('Q')},"<>Diarsipkan"))`
  });
  fillAll_(ss, 'Orderan', {
    4: `=IF($A2="","",IFERROR(INDEX(${rPl('B')},MATCH($C2,${rPl('A')},0)),"⚠ Pelanggan tidak ditemukan"))`,
    18: `=IF($A2="","",IF($J2="Dibatalkan",N($O2),IF(SUMIFS(${rD('F')},${rD('B')},$A2,${rD('G')},"<>Dibatalkan")>0,SUMIFS(${rD('F')},${rD('B')},$A2,${rD('G')},"<>Dibatalkan"),N($H2))))`,
    19: `=IF($A2="","",SUMIFS(${rP('R')},${rP('B')},$A2))`,
    20: `=IF($A2="","",MAX(0,$R2-$S2))`,
    21: `=IF($A2="","",IF($J2="Dibatalkan",IF($S2>$R2,"Perlu Refund",IF($T2>0,"Belum Lunas",IF($R2=0,"Tidak Ada Tagihan","Lunas"))),IF($R2=0,"Tidak Ada Tagihan",IF($S2<=0,"Belum Bayar",IF($S2<$R2,"Sebagian (DP)",IF($S2=$R2,"Lunas","Kelebihan Bayar"))))))`,
    22: `=IF($A2="","",IF(AND($J2<>"Dibatalkan",$Q2<>"Diarsipkan",$T2>0,ISNUMBER($N2)),IF($N2<TODAY(),"Ya","Tidak"),"Tidak"))`,
    23: `=IF($A2="","",IF(AND(ISNUMBER($I2),$J2<>"Selesai",$J2<>"Dibatalkan",$Q2<>"Diarsipkan"),IF($I2<TODAY(),"Ya","Tidak"),"Tidak"))`,
    24: `=IF($A2="","",IF(ISNUMBER($B2),MONTH($B2),"⚠"))`,
    25: `=IF($A2="","",IF(ISNUMBER($B2),YEAR($B2),"⚠"))`
  });
  
fillAll_(ss, 'DetailOrder', {
  3: `=IF($B2="","",IFERROR(VLOOKUP($B2,Orderan!$A$2:$E$${OM},5,FALSE),""))`,
  6: `=IF($A2="","",N($D2)*N($E2))`
});

  fillAll_(ss, 'Pembayaran', {
    10: `=IF($A2="","",IFERROR(MATCH($B2,Orderan!$A:$A,0),"TIDAK ADA"))`,
    11: `=IF($A2="","",IF(ISNUMBER($J2),INDEX(Orderan!$D:$D,$J2),"⚠ Order tidak ditemukan"))`,
    12: `=IF(ISNUMBER($J2),INDEX(Orderan!$F:$F,$J2),"")`,
    13: `=IF(ISNUMBER($J2),INDEX(Orderan!$J:$J,$J2),"")`,
    14: `=IF(ISNUMBER($J2),INDEX(Orderan!$U:$U,$J2),"")`,
    15: `=IF(ISNUMBER($J2),INDEX(Orderan!$Q:$Q,$J2),"")`,
    16: `=IF(ISNUMBER($C2),YEAR($C2),"")`,
    17: `=IF(ISNUMBER($C2),MONTH($C2),"")`,
    18: `=IF($A2="","",IF($I2<>"Valid",0,IF($H2="Refund",-N($D2),N($D2))))`
  });
  const mi = `MATCH($B2,Orderan!$A:$A,0)`;
  fillAll_(ss, 'Invoice', {
    4: `=IF($A2="","",IFERROR(INDEX(Orderan!$R:$R,${mi}),"⚠ Order tidak ditemukan"))`,
    5: `=IF($A2="","",IFERROR(INDEX(Orderan!$S:$S,${mi}),"⚠"))`,
    6: `=IF($A2="","",IFERROR(INDEX(Orderan!$T:$T,${mi}),"⚠"))`,
    7: `=IF($A2="","",IFERROR(IF(INDEX(Orderan!$J:$J,${mi})="Dibatalkan","Dibatalkan",IF(INDEX(Orderan!$T:$T,${mi})<=0,"Lunas",IF(INDEX(Orderan!$V:$V,${mi})="Ya","Jatuh Tempo","Belum Lunas"))),"⚠ Order tidak ditemukan"))`
  });
  applyFormats_(ss);
  applyValidations_(ss);
  applyFormatting_(ss);
  refreshFilterLists_(ss);

  toast_('Membangun Dashboard, Piutang, Validasi…');
  buildValidasi_(ss);
  buildPiutang_(ss);
  buildCetakInvoice_(ss);
  buildDashboard_(ss);
  installTriggers_(ss);

  SHEET_ORDER.forEach((n, i) => { ss.setActiveSheet(ss.getSheetByName(n)); ss.moveActiveSheet(i + 1); });
  ss.setActiveSheet(ss.getSheetByName('Dashboard'));
  log_('Setup', 'Sistem', '', '', '', 'Struktur diinisialisasi / diperbarui');
  SpreadsheetApp.flush();
  let msg = 'Setup selesai. Langkah berikut: jalankan isiDataContoh untuk menguji, atau mulai isi data.';
  const probe = String(ss.getSheetByName('Dashboard').getRange('Q4').getDisplayValue());
  if (/^#/.test(probe)) msg = 'PERINGATAN: rumus masih menampilkan ' + probe + '. Cek File → Settings → Locale = United States, lalu jalankan setup lagi.';
  if (Session.getScriptTimeZone() !== 'Asia/Jakarta')
    msg += '\n\nPERINGATAN: zona waktu skrip = ' + Session.getScriptTimeZone() + '. Ubah ke Asia/Jakarta di Project Settings agar tanggal tidak bergeser.';
  alert_(msg);
}

// ============================ PEMBANGUN SHEET ============================
function ensureSheet_(ss, name) { return ss.getSheetByName(name) || ss.insertSheet(name); }
function ensureRows_(sh, n) { const m = sh.getMaxRows(); if (m < n) sh.insertRowsAfter(m, n - m); }
function toast_(m) { SpreadsheetApp.getActive().toast(m, 'Apps Orderan', 5); }
function alert_(m) { try { SpreadsheetApp.getUi().alert(m); } catch (e) { Logger.log(m); } }

function buildTable_(ss, name) {
  const sh = ensureSheet_(ss, name);
  const head = HEAD[name], n = head.length, max = MAXR[name] || 1000;
  ensureRows_(sh, max + 1);
  if (sh.getMaxColumns() < n) sh.insertColumnsAfter(sh.getMaxColumns(), n - sh.getMaxColumns());
  sh.getRange(1, 1, 1, n).setValues([head]).setBackground(W.CHAR).setFontColor(W.GOLD)
    .setFontWeight('bold').setWrap(true).setVerticalAlignment('middle');
  (CALC[name] || []).forEach(c => {
    sh.getRange(1, c).setBackground('#5F5F5F').setFontColor('#FFFFFF');
    sh.getRange(2, c, max - 1, 1).setBackground(W.CALC);
  });
  sh.setFrozenRows(1);
  sh.setRowHeight(1, 44);
  (WIDTH[name] || []).forEach((w, i) => sh.setColumnWidth(i + 1, w));
  sh.setConditionalFormatRules([]);
  sh.getProtections(SpreadsheetApp.ProtectionType.RANGE).forEach(x => x.remove());
  return sh;
}

function fillAll_(ss, name, map) {
  const sh = ss.getSheetByName(name), max = MAXR[name];
  Object.keys(map).forEach(k => {
    const c = Number(k), first = sh.getRange(2, c);
    first.setFormula(map[k]);
    first.copyTo(sh.getRange(3, c, max - 2, 1));
  });
}

function applyFormats_(ss) {
  Object.keys(FORMATS).forEach(n => {
    const sh = ss.getSheetByName(n), max = MAXR[n] || 1000;
    Object.keys(FORMATS[n]).forEach(c => sh.getRange(2, Number(c), max - 1, 1).setNumberFormat(FORMATS[n][c]));
  });
}

function dvList_(sh, col, a1) {
  const rule = SpreadsheetApp.newDataValidation()
    .requireValueInRange(sh.getParent().getRange(a1), true).setAllowInvalid(false).build();
  sh.getRange(2, col, MAXR[sh.getName()] - 1, 1).setDataValidation(rule);
}
function dvDate_(sh, col) {
  const rule = SpreadsheetApp.newDataValidation().requireDate().setAllowInvalid(false)
    .setHelpText('Isi tanggal yang valid, mis. 27/10/2026').build();
  sh.getRange(2, col, MAXR[sh.getName()] - 1, 1).setDataValidation(rule);
}
function dvNum_(sh, col, min) {
  const rule = SpreadsheetApp.newDataValidation().requireNumberGreaterThanOrEqualTo(min).setAllowInvalid(false)
    .setHelpText('Isi angka ≥ ' + min).build();
  sh.getRange(2, col, MAXR[sh.getName()] - 1, 1).setDataValidation(rule);
}

function applyValidations_(ss) {
  const g = n => ss.getSheetByName(n);
  const PS = 'Pengaturan!$', L = c => `${PS}${c}$2:$${c}$30`;
  const pel = `Pelanggan!$A$2:$A$${CM}`, ord = `Orderan!$A$2:$A$${OM}`;
  let s = g('Pelanggan'); dvDate_(s, 4); dvList_(s, 10, L('E'));
  s = g('Orderan'); dvList_(s, 3, pel); dvList_(s, 6, L('C')); dvList_(s, 10, L('A')); dvList_(s, 11, L('B')); dvList_(s, 17, L('I'));
  [2, 9, 13, 14, 16].forEach(c => dvDate_(s, c)); dvNum_(s, 8, 0); dvNum_(s, 15, 0);
  s = g('DetailOrder'); dvList_(s, 2, ord); dvList_(s, 7, L('F')); dvNum_(s, 4, 0); dvNum_(s, 5, 0);
  s = g('Pembayaran'); dvList_(s, 2, ord); dvList_(s, 5, L('D')); dvList_(s, 8, L('G')); dvList_(s, 9, L('H')); dvDate_(s, 3);
  s.getRange(2, 4, PM - 1, 1).setDataValidation(SpreadsheetApp.newDataValidation()
    .requireNumberBetween(-999999999999, 999999999999).setAllowInvalid(false)
    .setHelpText('Isi nominal. Nilai negatif hanya untuk jenis Koreksi.').build());
  s = g('Invoice'); dvList_(s, 2, ord); dvDate_(s, 3);
}

function cf_(sh, a1, text, bg, fg) {
  const r = sh.getConditionalFormatRules();
  r.push(SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo(text)
    .setBackground(bg).setFontColor(fg).setRanges([sh.getRange(a1)]).build());
  sh.setConditionalFormatRules(r);
}

function applyFormatting_(ss) {
  const o = ss.getSheetByName('Orderan'), rng = (c) => `${c}2:${c}${OM}`;
  const GR = ['#D9F2E3', '#1B6B3A'], OR = ['#FDE8CF', '#9A5410'], RD = ['#FBE0DE', '#B02A26'], YL = ['#FFF3C4', '#7A6200'], GY = ['#E5E5E5', '#666666'];
  cf_(o, rng('J'), 'Selesai', ...GR); cf_(o, rng('J'), 'Sedang Dikerjakan', ...OR); cf_(o, rng('J'), 'Dibatalkan', ...GY);
  cf_(o, rng('J'), 'Revisi', '#EBDDF7', '#5B3A8C'); cf_(o, rng('J'), 'Menunggu Konfirmasi', ...YL);
  cf_(o, rng('U'), 'Lunas', ...GR); cf_(o, rng('U'), 'Belum Bayar', ...RD); cf_(o, rng('U'), 'Belum Lunas', ...RD);
  cf_(o, rng('U'), 'Sebagian (DP)', ...OR); cf_(o, rng('U'), 'Kelebihan Bayar', ...YL); cf_(o, rng('U'), 'Perlu Refund', ...YL);
  cf_(o, rng('V'), 'Ya', ...RD); cf_(o, rng('W'), 'Ya', ...RD);
  cf_(ss.getSheetByName('Pembayaran'), `I2:I${PM}`, 'Void', ...GY);
  cf_(ss.getSheetByName('Pembayaran'), `H2:H${PM}`, 'Refund', ...OR);
  cf_(ss.getSheetByName('Invoice'), `G2:G${IM}`, 'Lunas', ...GR);
  cf_(ss.getSheetByName('Invoice'), `G2:G${IM}`, 'Jatuh Tempo', ...RD);
  // Peringatan (bukan blokir) bila kolom otomatis diedit manual
  const warn = (n, list) => list.forEach(a => ss.getSheetByName(n).getRange(a).protect()
    .setWarningOnly(true).setDescription('Kolom otomatis — jangan diubah manual'));
  warn('Pelanggan', [`A2:A${CM}`, `F2:I${CM}`]);
  warn('Orderan', [`A2:A${OM}`, `D2:D${OM}`, `R2:Z${OM}`]);
  warn('DetailOrder', [`A2:A${DM}`, `F2:F${DM}`]);
  warn('Pembayaran', [`A2:A${PM}`, `J2:R${PM}`]);
  warn('Invoice', [`A2:A${IM}`, `D2:G${IM}`]);
  ss.getSheetByName('ActivityLogs').protect().setWarningOnly(true).setDescription('Log hanya-tambah');
}

// =============================== PENGATURAN ==============================
function buildPengaturan_(ss) {
  const sh = ensureSheet_(ss, 'Pengaturan'), L = LISTS;
  const cols = [['Status Pengerjaan', L.statusKerja], ['Prioritas', L.prioritas], ['Jenis Desain', L.jenisDesain],
    ['Metode Pembayaran', L.metode], ['Status Pelanggan', L.statusPelanggan], ['Status Item', L.statusItem],
    ['Jenis Transaksi', L.jenisBayar], ['Status Transaksi', L.statusTrx], ['Status Data', L.statusData]];
  cols.forEach((c, i) => {
    sh.getRange(1, i + 1).setValue(c[0]);
    if (sh.getRange(2, i + 1).getValue() === '') sh.getRange(2, i + 1, c[1].length, 1).setValues(c[1].map(x => [x]));
  });
  ['Filter: Tahun','Filter: Bulan','Filter: Status Kerja','Filter: Status Bayar','Filter: Jenis Desain','Filter: Pelanggan']
    .forEach((h, i) => sh.getRange(1, 10 + i).setValue(h));
  sh.getRange('Q1:R1').setValues([['Counter ID (jangan diubah)', 'Nilai Terakhir']]);
  sh.getRange('T1:U1').setValues([['Pengaturan Usaha', 'Nilai']]);
  if (sh.getRange('T2').getValue() === '')
    sh.getRange('T2:U7').setValues([['Nama Usaha', 'Nama Usaha Anda'], ['Alamat', ''], ['WhatsApp', ''],
      ['Rekening Pembayaran', ''], ['Zona Waktu', 'Asia/Jakarta'], ['Mata Uang', 'IDR']]);
  sh.getRange('U2:U11').setNumberFormat('@');
  if (sh.getRange('U2').getValue() === 'Nama Usaha Anda') sh.getRange('U2').setValue('ORDERDESAIN');
  if (sh.getRange('T8').getValue() === '')
    sh.getRange('T8:U11').setValues([['Bank / Rekening', 'MANDIRI — 1710006977667'], ['Nomor DANA', '089512352996'],
      ['Atas Nama', 'MOCHAMMAD FATKHUR AFRULLOH'], ['Pesan Penutup', 'Terima kasih telah mempercayakan pesanan desain kepada kami. 🙏']]);
  sh.getRange('A1:U1').setBackground(W.CHAR).setFontColor(W.GOLD).setFontWeight('bold').setWrap(true);
  sh.setFrozenRows(1);
  sh.setColumnWidths(1, 21, 150);
  sh.setColumnWidth(16, 30); sh.setColumnWidth(19, 30);
}

function refreshFilterLists_(ss) {
  const sh = ss.getSheetByName('Pengaturan');
  const years = ['Tahun ini']; for (let y = 2024; y <= 2032; y++) years.push(y);
  const jenis = sh.getRange('C2:C30').getValues().map(r => r[0]).filter(String);
  const pel = Array.from(new Set(ss.getSheetByName('Pelanggan').getRange(2, 2, CM - 1, 1).getValues().map(r => r[0]).filter(String)));
  const cols = {
    10: years, 11: ['Bulan ini', 'Semua'].concat(BULAN), 12: ['Semua'].concat(LISTS.statusKerja),
    13: ['Semua', 'Belum Bayar', 'Sebagian (DP)', 'Lunas', 'Kelebihan Bayar', 'Tidak Ada Tagihan', 'Belum Lunas', 'Perlu Refund'],
    14: ['Semua'].concat(jenis), 15: ['Semua'].concat(pel)
  };
  Object.keys(cols).forEach(k => {
    const c = Number(k), v = cols[k];
    sh.getRange(2, c, 1000, 1).clearContent();
    sh.getRange(2, c, v.length, 1).setValues(v.map(x => [x]));
  });
}

// ============================== ID & TRIGGER =============================
/** ID unik tanpa nomor baris. Counter disimpan di Pengaturan!Q:R, dikunci LockService. */
function nextId_(key, prefix, pad) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const sh = SpreadsheetApp.getActive().getSheetByName('Pengaturan');
    const v = sh.getRange(2, 17, 60, 1).getValues();
    let row = -1;
    for (let i = 0; i < v.length; i++) if (v[i][0] === key) { row = i + 2; break; }
    if (row < 0) {
      for (let i = 0; i < v.length; i++) if (v[i][0] === '') { row = i + 2; break; }
      sh.getRange(row, 17, 1, 2).setValues([[key, 0]]);
    }
    const n = Number(sh.getRange(row, 18).getValue()) + 1;
    sh.getRange(row, 18).setValue(n);
    SpreadsheetApp.flush();
    return prefix + String(n).padStart(pad, '0');
  } finally { lock.releaseLock(); }
}

const ID_RULES = {
  Orderan: { min: 2, max: 17, stamp: 26, dateCol: 2,
    make: d => nextId_('ORD-' + d.getFullYear(), 'ORD-' + d.getFullYear() + '-', 4),
    defaults: { 2: 'today', 10: 'Belum Dikerjakan', 11: 'Normal', 17: 'Aktif' } },
  Pelanggan: { min: 2, max: 10, make: () => nextId_('PLG', 'PLG-', 4), defaults: { 4: 'today', 10: 'Aktif' } },
  DetailOrder: { min: 2, max: 8, make: () => nextId_('DTL', 'DTL-', 4), defaults: { 7: 'Belum Dikerjakan' } },
  Pembayaran: { min: 2, max: 9, make: () => nextId_('PAY', 'PAY-', 6), defaults: { 3: 'today', 8: 'Pembayaran', 9: 'Valid' } },
  Invoice: { min: 2, max: 9, dateCol: 3,
    make: d => nextId_('INV-' + d.getFullYear(), 'INV-' + d.getFullYear() + '-', 4), defaults: { 3: 'today' } }
};

function installTriggers_(ss) {
  ScriptApp.getProjectTriggers().forEach(t => { if (t.getHandlerFunction() === 'onEditInstalled') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('onEditInstalled').forSpreadsheet(ss).onEdit().create();
}

/** Trigger edit: buat ID + nilai default untuk baris baru, cap waktu, dan catat perubahan. */
function onEditInstalled(e) {
  try {
    if (!e || !e.range) return;
    const sh = e.range.getSheet(), name = sh.getName(), rule = ID_RULES[name];
    if (!rule) return;
    const r1 = Math.max(2, e.range.getRow()), r2 = e.range.getLastRow();
    const c1 = e.range.getColumn(), c2 = e.range.getLastColumn();
    if (r2 < 2 || c2 < rule.min || c1 > rule.max) return;
    const single = e.range.getNumRows() === 1 && e.range.getNumColumns() === 1;
    for (let r = r1; r <= r2; r++) {
      const idCell = sh.getRange(r, 1);
      let id = idCell.getValue();
      if (id === '') {
        const vals = sh.getRange(r, rule.min, 1, rule.max - rule.min + 1).getValues()[0];
        if (!vals.some(v => v !== '')) continue;
        const today = new Date(); today.setHours(0, 0, 0, 0);
        Object.keys(rule.defaults).forEach(k => {
          const c = Number(k);
          if (vals[c - rule.min] === '') sh.getRange(r, c).setValue(rule.defaults[k] === 'today' ? today : rule.defaults[k]);
        });
        let d = today;
        if (rule.dateCol) { const v = sh.getRange(r, rule.dateCol).getValue(); if (v instanceof Date) d = v; }
        id = rule.make(d);
        idCell.setValue(id);
        log_('Tambah', name, id, '', '', 'Baris baru dibuat');
      } else if (single && c1 > 1) {
        const aksi = (name === 'Orderan' && c1 === 10) ? 'Ubah Status'
          : (name === 'Pembayaran' && c1 === 9 && e.value === 'Void') ? 'Void Pembayaran' : 'Ubah';
        log_(aksi, name, id, e.oldValue === undefined ? '' : e.oldValue, e.value === undefined ? '' : e.value, HEAD[name][c1 - 1]);
      }
      if (rule.stamp) sh.getRange(r, rule.stamp).setValue(new Date());
    }
    if (name === 'Orderan' && single && c1 === 10) {
      const today = new Date(); today.setHours(0, 0, 0, 0);
      if (e.value === 'Selesai' && sh.getRange(r1, 13).getValue() === '') sh.getRange(r1, 13).setValue(today);
      if (e.value === 'Dibatalkan' && sh.getRange(r1, 16).getValue() === '') sh.getRange(r1, 16).setValue(today);
    }
  } catch (err) { log_('Error', 'onEditInstalled', '', '', '', String(err)); }
}

function log_(aksi, entitas, id, lama, baru, ket) {
  const sh = SpreadsheetApp.getActive().getSheetByName('ActivityLogs');
  if (!sh) return;
  let u = ''; try { u = Session.getActiveUser().getEmail(); } catch (e) {}
  sh.appendRow([new Date(), u, aksi, entitas, id, lama, baru, ket]);
}

// ============================== VALIDASI =================================
function buildValidasi_(ss) {
  const sh = ensureSheet_(ss, 'Validasi');
  sh.clear(); sh.setConditionalFormatRules([]);
  sh.getRange('A1').setValue('VALIDASI DATA').setFontSize(16).setFontWeight('bold');
  sh.getRange('A2').setValue('Total peringatan').setFontWeight('bold');
  sh.getRange('B2').setFormula('=SUM(B5:B13)+IF(B18<>0,1,0)').setFontWeight('bold');
  sh.getRange('A4:D4').setValues([['Pemeriksaan', 'Jumlah', 'Status', 'Cara memperbaiki']]);
  const chk = [
    ['Order dengan pelanggan tidak ditemukan', `=COUNTIF(${rO('D')},"⚠*")`, 'Isi ID Pelanggan yang ada di sheet Pelanggan.'],
    ['Order dengan Tanggal Order kosong / bukan tanggal', `=COUNTIF(${rO('X')},"⚠")`, 'Isi Tanggal Order dengan tanggal valid.'],
    ['Order Selesai tanpa Tanggal Selesai', `=COUNTIFS(${rO('A')},"<>",${rO('J')},"Selesai",${rO('M')},"")`, 'Isi Tanggal Selesai.'],
    ['Pembayaran dengan ID Order tidak ditemukan', `=COUNTIF(${rP('J')},"TIDAK ADA")`, 'Perbaiki ID Order pada sheet Pembayaran.'],
    ['Pembayaran tanpa Tanggal Pembayaran', `=COUNTIFS(${rP('A')},"<>",${rP('C')},"")`, 'Isi Tanggal Pembayaran (uang masuk dihitung per tanggal ini).'],
    ['Order kelebihan bayar', `=COUNTIF(${rO('U')},"Kelebihan Bayar")`, 'Periksa input ganda; Void pembayaran yang salah atau catat Refund.'],
    ['Order dibatalkan yang perlu refund', `=COUNTIF(${rO('U')},"Perlu Refund")`, 'Catat transaksi Jenis = Refund.'],
    ['ID Order ganda', `=SUMPRODUCT((${rO('A')}<>"")*(COUNTIF(${rO('A')},${rO('A')})>1))`, 'ID tidak boleh sama. Jangan salin-tempel ID.'],
    ['Referensi transaksi ganda pada order yang sama (status Valid)', `=SUMPRODUCT((${rP('G')}<>"")*(${rP('I')}="Valid")*(COUNTIFS(${rP('B')},${rP('B')},${rP('G')},${rP('G')},${rP('I')},"Valid")>1))`, 'Kemungkinan pembayaran tercatat dua kali. Void salah satunya.']
  ];
  chk.forEach((c, i) => {
    const r = 5 + i;
    sh.getRange(r, 1).setValue(c[0]); sh.getRange(r, 2).setFormula(c[1]);
    sh.getRange(r, 3).setFormula(`=IF(B${r}>0,"⚠ Periksa","✔ OK")`); sh.getRange(r, 4).setValue(c[2]);
  });
  sh.getRange('A15:D15').setValues([['Rekonsiliasi uang masuk', 'Nilai', 'Status', 'Keterangan']]);
  sh.getRange('A16').setValue('Total nilai bersih di sheet Pembayaran'); sh.getRange('B16').setFormula(`=SUM(${rP('R')})`);
  sh.getRange('A17').setValue('Total pembayaran di sheet Orderan'); sh.getRange('B17').setFormula(`=SUM(${rO('S')})`);
  sh.getRange('A18').setValue('Selisih'); sh.getRange('B18').setFormula('=ROUND(B16-B17,0)');
  sh.getRange('C18').setFormula('=IF(B18=0,"✔ OK","⚠ Periksa")');
  sh.getRange('D18').setValue('Selisih ≠ 0 berarti ada pembayaran yang tidak tertaut ke order yang ada.');
  ['A4:D4', 'A15:D15'].forEach(a => sh.getRange(a).setBackground(W.CHAR).setFontColor(W.GOLD).setFontWeight('bold'));
  sh.getRange('B16:B18').setNumberFormat(RP);
  sh.setColumnWidths(1, 1, 420); sh.setColumnWidth(2, 130); sh.setColumnWidth(3, 110); sh.setColumnWidth(4, 520);
  const r = sh.getConditionalFormatRules();
  r.push(SpreadsheetApp.newConditionalFormatRule().whenTextStartsWith('⚠').setBackground('#FBE0DE').setFontColor('#B02A26').setRanges([sh.getRange('C5:C18')]).build());
  r.push(SpreadsheetApp.newConditionalFormatRule().whenTextStartsWith('✔').setBackground('#D9F2E3').setFontColor('#1B6B3A').setRanges([sh.getRange('C5:C18')]).build());
  sh.setConditionalFormatRules(r);
}

// =============================== PIUTANG =================================
function buildPiutang_(ss) {
  const sh = ensureSheet_(ss, 'Piutang');
  const keepPel = sh.getRange('H4').getValue() || 'Semua';
  sh.getCharts().forEach(c => sh.removeChart(c));
  const all = sh.getRange(1, 1, sh.getMaxRows(), sh.getMaxColumns());
  all.breakApart(); all.clear(); sh.setConditionalFormatRules([]);
  ensureRows_(sh, 1000);
  all.setBackground(W.BG).setFontFamily('Arial').setFontSize(10);
  sh.setHiddenGridlines(true);
  sh.getRange('A1:J1').merge().setValue('REKAP PIUTANG — posisi saat ini, semua bulan').setBackground(W.CHAR).setFontColor(W.GOLD).setFontWeight('bold').setFontSize(16);
  sh.setRowHeight(1, 38);
  const base = `${rO('A')},"<>",${rO('Q')},"<>Diarsipkan"`;
  const rows = [
    ['Total Seluruh Tagihan', `=SUMIFS(${rO('R')},${base})`, RP],
    ['Total Pembayaran Diterima (bersih refund)', `=SUMIFS(${rO('S')},${base})`, RP],
    ['Total Piutang Belum Lunas', `=SUMIFS(${rO('T')},${base})`, RP],
    ['Jumlah Order dengan Piutang', `=COUNTIFS(${base},${rO('T')},">0")`, '0'],
    ['Piutang Jatuh Tempo (Rp)', `=SUMIFS(${rO('T')},${base},${rO('V')},"Ya")`, RP],
    ['Jumlah Order Jatuh Tempo', `=COUNTIFS(${base},${rO('V')},"Ya")`, '0'],
    ['Order Perlu Refund / Kelebihan Bayar', `=COUNTIFS(${base},${rO('U')},"Perlu Refund")+COUNTIFS(${base},${rO('U')},"Kelebihan Bayar")`, '0']
  ];
  rows.forEach((r, i) => {
    sh.getRange(3 + i, 1).setValue(r[0]).setFontWeight('bold');
    sh.getRange(3 + i, 2).setFormula(r[1]).setNumberFormat(r[2]).setHorizontalAlignment('right');
  });
  sh.getRange('A3:B9').setBackground('#FFFFFF').setBorder(true, true, true, true, true, true, '#D9D9D3', SpreadsheetApp.BorderStyle.SOLID);
  sh.getRange('B7').setFontColor(W.RED); sh.getRange('B5').setFontColor(W.RED);
  sh.getRange('D3').setValue('Pelanggan dengan Piutang Terbesar (10 teratas)').setFontWeight('bold');
  sh.getRange('D4:E4').setValues([['Pelanggan', 'Piutang']]).setBackground(W.CHAR).setFontColor(W.GOLD).setFontWeight('bold');
  sh.getRange('D5').setFormula(`=IFERROR(ARRAY_CONSTRAIN(SORT(FILTER(CHOOSECOLS(Pelanggan!$A$2:$J$${CM},2,9),${rPl('A')}<>"",${rPl('I')}>0),2,FALSE),10,2),"Tidak ada piutang")`);
  sh.getRange('E5:E14').setNumberFormat(RP);
  sh.getRange('A17:J17').merge().setValue('DAFTAR ORDER BELUM LUNAS (urut sisa piutang terbesar)').setBackground(W.LGOLD).setFontWeight('bold');
  sh.getRange('A18:J18').setValues([['ID Order', 'Pelanggan', 'Proyek', 'Tanggal Order', 'Deadline', 'Total Tagihan', 'Total Dibayar', 'Sisa Piutang', 'Status', 'Jatuh Tempo Bayar']])
    .setBackground(W.CHAR).setFontColor(W.GOLD).setFontWeight('bold').setWrap(true);
  // --- lihat piutang 1 pelanggan + subtotal ---
  sh.getRange('G3').setValue('Lihat Piutang 1 Pelanggan').setFontWeight('bold');
  sh.getRange('G4').setValue('Pilih pelanggan:').setFontWeight('bold');
  sh.getRange('H4').setValue(keepPel).setBackground('#FFFFFF').setFontWeight('bold')
    .setBorder(true, true, true, true, true, true, W.GOLD, SpreadsheetApp.BorderStyle.SOLID_MEDIUM)
    .setDataValidation(SpreadsheetApp.newDataValidation()
      .requireValueInRange(ss.getRange('Pengaturan!$O$2:$O$1001'), true).setAllowInvalid(false).build());
  const pc = `${rO('A')},"<>",${rO('Q')},"<>Diarsipkan",${rO('T')},">0",${rO('D')},IF($H$4="Semua","<>§",$H$4)`;
  const sub = [
    ['Order belum lunas', `=COUNTIFS(${pc})`, '0'],
    ['Subtotal Total Tagihan', `=SUMIFS(${rO('R')},${pc})`, RP],
    ['Subtotal Total Dibayar', `=SUMIFS(${rO('S')},${pc})`, RP],
    ['Subtotal Sisa Piutang', `=SUMIFS(${rO('T')},${pc})`, RP]
  ];
  sub.forEach((r, i) => {
    sh.getRange(5 + i, 7).setValue(r[0]).setFontWeight('bold');
    sh.getRange(5 + i, 8).setFormula(r[1]).setNumberFormat(r[2]).setHorizontalAlignment('right');
  });
  sh.getRange('G5:H8').setBackground('#FFFFFF').setBorder(true, true, true, true, true, true, '#D9D9D3', SpreadsheetApp.BorderStyle.SOLID);
  sh.getRange('H8').setFontColor(W.RED).setFontWeight('bold');
  sh.setColumnWidth(7, 200);
  sh.getRange('A17').setFormula('="DAFTAR ORDER BELUM LUNAS — "&IF($H$4="Semua","semua pelanggan",$H$4)&" (urut sisa piutang terbesar)"');
  sh.getRange('A19').setFormula(`=IFERROR(SORT(FILTER(CHOOSECOLS(Orderan!$A$2:$Z$${OM},1,4,5,2,9,18,19,20,21,22),${rO('A')}<>"",${rO('Q')}<>"Diarsipkan",${rO('T')}>0,(($H$4="Semua")+(${rO('D')}=$H$4)>0)),8,FALSE),"Tidak ada piutang aktif")`);
  sh.getRange('D19:E1000').setNumberFormat(TGL);
  sh.getRange('F19:H1000').setNumberFormat(RP);
  sh.setColumnWidths(1, 10, 130); sh.setColumnWidth(1, 270); sh.setColumnWidth(2, 170); sh.setColumnWidth(3, 190); sh.setColumnWidth(4, 170);
  cf_(sh, 'J19:J1000', 'Ya', '#FBE0DE', '#B02A26');
}

// =============================== DASHBOARD ===============================
function buildDashboard_(ss) {
  const sh = ensureSheet_(ss, 'Dashboard');
  const keep = sh.getRange('A5:F5').getValues()[0];
  sh.getCharts().forEach(c => sh.removeChart(c));
  sh.setConditionalFormatRules([]);
  ensureRows_(sh, 130);
  if (sh.getMaxColumns() < 17) sh.insertColumnsAfter(sh.getMaxColumns(), 17 - sh.getMaxColumns());
  const all = sh.getRange(1, 1, sh.getMaxRows(), sh.getMaxColumns());
  all.breakApart(); all.clear(); all.clearDataValidations();
  all.setBackground(W.BG).setFontFamily('Arial').setFontSize(10).setVerticalAlignment('middle');
  sh.setHiddenGridlines(true);
  sh.setColumnWidths(1, 13, 105); sh.setColumnWidth(14, 20); sh.setColumnWidth(16, 200); sh.setColumnWidth(17, 120);

  // --- sel kontrol (kriteria efektif dari filter) ---
  const YR = '$Q$4', MC = '$Q$6', STK = '$Q$7', STB = '$Q$8', JNS = '$Q$9', PEL = '$Q$10', DS = '$Q$11', DE = '$Q$12';
  const arr = '{' + BULAN.map(b => '"' + b + '"').join(',') + '}';
  const ctl = [
    ['Tahun efektif', '=IF(OR($A$5="Tahun ini",$A$5=""),YEAR(TODAY()),$A$5)'],
    ['Bulan efektif (0 = semua)', `=IF($B$5="Bulan ini",MONTH(TODAY()),IF(OR($B$5="Semua",$B$5=""),0,MATCH($B$5,${arr},0)))`],
    ['Kriteria bulan', '=IF($Q$5=0,">=1",$Q$5)'],
    ['Kriteria status kerja', '=IF(OR($C$5="Semua",$C$5=""),"<>§",$C$5)'],
    ['Kriteria status bayar', '=IF(OR($D$5="Semua",$D$5=""),"<>§",$D$5)'],
    ['Kriteria jenis desain', '=IF(OR($E$5="Semua",$E$5=""),"<>§",$E$5)'],
    ['Kriteria pelanggan', '=IF(OR($F$5="Semua",$F$5=""),"<>§",$F$5)'],
    ['Awal periode', '=IF($Q$5=0,DATE($Q$4,1,1),DATE($Q$4,$Q$5,1))'],
    ['Akhir periode (eksklusif)', '=IF($Q$5=0,DATE($Q$4+1,1,1),DATE($Q$4,$Q$5+1,1))']
  ];
  sh.getRange('P3').setValue('KONTROL (otomatis, jangan diubah)').setFontWeight('bold');
  ctl.forEach((c, i) => { sh.getRange(4 + i, 16).setValue(c[0]); sh.getRange(4 + i, 17).setFormula(c[1]); });
  sh.getRange('P3:Q12').setFontColor('#9A9A9A').setFontSize(9);
  sh.getRange('Q11:Q12').setNumberFormat(TGL);

  // --- judul, banner, filter ---
  const bar = (row, content, dark) => {
    const g = sh.getRange(row, 1, 1, 13).merge(), c = sh.getRange(row, 1);
    if (String(content).charAt(0) === '=') c.setFormula(content); else c.setValue(content);
    g.setBackground(dark ? W.CHAR : W.LGOLD).setFontColor(dark ? W.GOLD : W.CHAR).setFontWeight('bold').setFontSize(dark ? 18 : 11);
  };
  bar(1, 'APPS ORDERAN — Dashboard', true); sh.setRowHeight(1, 40);
  sh.getRange('A2:M2').merge().setBackground(W.CHAR).setFontColor('#BBBBBB').setFontSize(9);
  sh.getRange('A2').setFormula('="Diperbarui "&TEXT(NOW(),"dd/MM/yyyy HH:mm")&" WIB · semua angka dihitung langsung dari sheet Orderan, Pembayaran, Pelanggan"');
  sh.getRange('A3:M3').merge().setFontWeight('bold');
  sh.getRange('A3').setFormula('=IF(Validasi!$B$2>0,"⚠ Ada "&Validasi!$B$2&" peringatan data — buka sheet Validasi untuk detail","✔ Data konsisten — tidak ada peringatan")');
  sh.getRange('A4:F4').setValues([['Tahun', 'Bulan', 'Status Pengerjaan', 'Status Pembayaran', 'Jenis Desain', 'Pelanggan']])
    .setFontWeight('bold').setFontSize(9).setFontColor('#555555');
  const defs = ['Tahun ini', 'Bulan ini', 'Semua', 'Semua', 'Semua', 'Semua'];
  sh.getRange('A5:F5').setValues([keep.map((v, i) => v === '' ? defs[i] : v)])
    .setBackground('#FFFFFF').setBorder(true, true, true, true, true, true, W.GOLD, SpreadsheetApp.BorderStyle.SOLID_MEDIUM).setFontWeight('bold');
  ['J', 'K', 'L', 'M', 'N', 'O'].forEach((c, i) => {
    const last = c === 'O' ? 1001 : 30;
    sh.getRange(5, i + 1).setDataValidation(SpreadsheetApp.newDataValidation()
      .requireValueInRange(ss.getRange(`Pengaturan!$${c}$2:$${c}$${last}`), true).setAllowInvalid(false).build());
  });
  sh.setFrozenRows(5);

  // --- kartu statistik ---
  const base = `${rO('A')},"<>",${rO('Q')},"<>Diarsipkan",${rO('F')},${JNS},${rO('D')},${PEL}`;
  const perF = `${rO('Y')},${YR},${rO('X')},${MC}`;
  const flt = `${rO('J')},${STK},${rO('U')},${STB}`;
  const notB = `${rO('J')},"<>Dibatalkan"`;
  const payF = `${rP('O')},"<>Diarsipkan",${rP('L')},${JNS},${rP('K')},${PEL},${rP('M')},${STK},${rP('N')},${STB}`;
  const per = `IF($Q$5=0,"Tahun "&$Q$4,INDEX($A$17:$A$28,$Q$5)&" "&$Q$4)`;
  bar(7, 'KARTU STATISTIK', false);
  const cards = [
    { t: `="Total Order "&${per}`, f: `=COUNTIFS(${base},${perF},${flt},${notB})`, cap: 'Periode terpilih · tanpa order batal', col: W.CHAR },
    { t: '="Total Order Tahun "&$Q$4', f: `=COUNTIFS(${base},${rO('Y')},${YR},${flt},${notB})`, cap: 'Sepanjang tahun terpilih', col: W.CHAR },
    { t: 'Belum Dikerjakan', f: `=COUNTIFS(${base},${rO('J')},"Belum Dikerjakan")`, cap: 'Posisi saat ini', col: '#7A7A7A' },
    { t: 'Sedang Dikerjakan', f: `=COUNTIFS(${base},${rO('J')},"Sedang Dikerjakan")`, cap: 'Posisi saat ini', col: W.ORANGE },
    { t: 'Order Selesai', f: `=COUNTIFS(${base},${rO('J')},"Selesai",${rO('M')},">="&${DS},${rO('M')},"<"&${DE})`, cap: 'Menurut tanggal selesai · periode', col: W.GREEN },
    { t: 'Order Terlambat', f: `=COUNTIFS(${base},${rO('W')},"Ya")`, cap: 'Deadline lewat · posisi saat ini', col: W.RED },
    { t: `="Nilai Order "&${per}`, f: `=SUMIFS(${rO('R')},${base},${perF},${flt},${notB})`, cap: 'Nilai tagihan, bukan uang masuk', col: W.CHAR, money: true },
    { t: `="Uang Masuk "&${per}`, f: `=SUMIFS(${rP('R')},${rP('P')},${YR},${rP('Q')},${MC},${payF})`, cap: 'Uang diterima bersih (refund mengurangi)', col: W.GREEN, money: true },
    { t: 'Total Piutang Aktif', f: `=SUMIFS(${rO('T')},${base})`, cap: 'Semua bulan · posisi saat ini', col: W.RED, money: true },
    { t: 'Order Belum Lunas', f: `=COUNTIFS(${base},${rO('T')},">0")`, cap: 'Semua bulan · posisi saat ini', col: W.RED }
  ];
  cards.forEach((c, i) => {
    const r0 = i < 5 ? 8 : 11, col = (i % 5) * 2 + 1;
    const lab = sh.getRange(r0, col, 1, 2).merge(), val = sh.getRange(r0 + 1, col, 1, 2).merge(), cap = sh.getRange(r0 + 2, col, 1, 2).merge();
    if (c.t.charAt(0) === '=') sh.getRange(r0, col).setFormula(c.t); else sh.getRange(r0, col).setValue(c.t);
    sh.getRange(r0 + 1, col).setFormula(c.f);
    sh.getRange(r0 + 2, col).setValue(c.cap);
    lab.setBackground(W.CHAR).setFontColor(W.GOLD).setFontWeight('bold').setHorizontalAlignment('center').setFontSize(10);
    val.setBackground('#FFFFFF').setFontColor(c.col).setFontWeight('bold').setFontSize(c.money ? 17 : 22).setHorizontalAlignment('center').setNumberFormat(c.money ? RP : '0');
    cap.setBackground('#FFFFFF').setFontColor('#888888').setFontSize(8).setHorizontalAlignment('center');
    sh.getRange(r0, col, 3, 2).setBorder(true, true, true, true, false, false, '#D9D9D3', SpreadsheetApp.BorderStyle.SOLID);
  });
  [8, 11].forEach(r => sh.setRowHeight(r, 26)); [9, 12].forEach(r => sh.setRowHeight(r, 44));

  // --- rekap bulanan ---
  bar(15, '="REKAP ORDER BULANAN — "&$Q$4', false);
  const mh = ['Bulan', 'Total Order', 'Belum Dikerjakan', 'Sedang Dikerjakan', 'Menunggu / Revisi', 'Selesai', 'Dibatalkan', 'Terlambat', 'Total Nilai Order', 'Uang Masuk', 'Sisa Piutang', 'Selesai (Tgl Selesai)', 'Pelanggan Baru'];
  sh.getRange(16, 1, 1, 13).setValues([mh]).setBackground(W.CHAR).setFontColor(W.GOLD).setFontWeight('bold').setWrap(true).setHorizontalAlignment('center');
  sh.setRowHeight(16, 42);
  sh.getRange(17, 1, 12, 1).setValues(BULAN.map(b => [b]));
  const frm = BULAN.map((b, i) => {
    const m = i + 1, pm = `${rO('Y')},${YR},${rO('X')},${m}`;
    const st = s => `COUNTIFS(${base},${pm},${flt},${rO('J')},"${s}")`;
    const d1 = `DATE(${YR},${m},1)`, d2 = `DATE(${YR},${m + 1},1)`;
    return [
      `=COUNTIFS(${base},${pm},${flt},${notB})`,
      '=' + st('Belum Dikerjakan'), '=' + st('Sedang Dikerjakan'),
      '=' + st('Menunggu Konfirmasi') + '+' + st('Revisi'), '=' + st('Selesai'), '=' + st('Dibatalkan'),
      `=COUNTIFS(${base},${pm},${flt},${rO('W')},"Ya")`,
      `=SUMIFS(${rO('R')},${base},${pm},${flt},${notB})`,
      `=SUMIFS(${rP('R')},${rP('P')},${YR},${rP('Q')},${m},${payF})`,
      `=SUMIFS(${rO('T')},${base},${pm},${flt})`,
      `=COUNTIFS(${base},${flt},${rO('J')},"Selesai",${rO('M')},">="&${d1},${rO('M')},"<"&${d2})`,
      `=COUNTIFS(${rPl('A')},"<>",${rPl('D')},">="&${d1},${rPl('D')},"<"&${d2})`
    ];
  });
  sh.getRange(17, 2, 12, 12).setFormulas(frm);
  sh.getRange(29, 1).setValue('TOTAL');
  const tot = []; for (let c = 2; c <= 13; c++) { const L = String.fromCharCode(64 + c); tot.push(`=SUM(${L}17:${L}28)`); }
  sh.getRange(29, 2, 1, 12).setFormulas([tot]);
  sh.getRange('A17:M29').setBackground('#FFFFFF').setBorder(true, true, true, true, true, true, '#E0E0DA', SpreadsheetApp.BorderStyle.SOLID);
  sh.getRange('B17:H29').setNumberFormat('0'); sh.getRange('L17:M29').setNumberFormat('0');
  sh.getRange('I17:K29').setNumberFormat(RP);
  sh.getRange('A29:M29').setFontWeight('bold').setBackground(W.LGOLD);
  sh.getRange('B17:M29').setHorizontalAlignment('right');
  sh.getRange('H17:H28').setFontColor(W.RED);
  sh.getRange('A31:M31').merge().setFormula('=IF(MAX($B$17:$B$28)=0,"Belum ada order pada tahun "&$Q$4&".","Bulan dengan order terbanyak: "&INDEX($A$17:$A$28,MATCH(MAX($B$17:$B$28),$B$17:$B$28,0))&" ("&MAX($B$17:$B$28)&" order).")');
  sh.getRange('A32:M32').merge().setFormula('=IF($Q$5=0,"Pilih satu bulan pada filter untuk membandingkan dengan bulan sebelumnya.",IF($Q$5=1,"Januari tidak punya bulan pembanding pada tahun yang sama.","Order "&INDEX($A$17:$A$28,$Q$5)&": "&INDEX($B$17:$B$28,$Q$5)&" vs "&INDEX($B$17:$B$28,$Q$5-1)&" ("&INDEX($A$17:$A$28,$Q$5-1)&"). Uang masuk: Rp "&FIXED(INDEX($J$17:$J$28,$Q$5),0)&" vs Rp "&FIXED(INDEX($J$17:$J$28,$Q$5-1),0)&"."))');
  sh.getRange('A33:M33').merge().setFormula('="Piutang aktif saat ini: Rp "&FIXED($G$12,0)&" dari "&$I$12&" order belum lunas. Tahun "&$Q$4&": uang masuk Rp "&FIXED($J$29,0)&" dari nilai order Rp "&FIXED($I$29,0)&"."');
  sh.getRange('A31:A33').setFontStyle('italic').setFontColor('#444444');

  // --- grafik ---
  bar(35, 'GRAFIK', false);
  sh.insertChart(sh.newChart().setChartType(Charts.ChartType.COLUMN).addRange(sh.getRange('A16:B28')).setNumHeaders(1)
    .setPosition(36, 1, 0, 0).setOption('title', 'Order per Bulan').setOption('width', 620).setOption('height', 300)
    .setOption('colors', [W.GOLD]).setOption('legend', { position: 'none' }).build());
  sh.insertChart(sh.newChart().setChartType(Charts.ChartType.COLUMN).addRange(sh.getRange('A16:A28')).addRange(sh.getRange('I16:K28')).setNumHeaders(1)
    .setPosition(36, 7, 0, 0).setOption('title', 'Nilai Order, Uang Masuk, dan Piutang (Rp)').setOption('width', 640).setOption('height', 300)
    .setOption('colors', [W.CHAR, W.GREEN, W.RED]).setOption('legend', { position: 'bottom' }).build());

  // --- rekap pekerjaan ---
  bar(53, 'REKAP PEKERJAAN (periode terpilih)', false);
  sh.getRange('A54:C54').setValues([['Status', 'Jumlah', '% order aktif']]).setBackground(W.CHAR).setFontColor(W.GOLD).setFontWeight('bold');
  const act = ['Belum Dikerjakan', 'Sedang Dikerjakan', 'Menunggu Konfirmasi', 'Revisi', 'Selesai'];
  sh.getRange(55, 1, 5, 1).setValues(act.map(s => [s]));
  sh.getRange(55, 2, 5, 1).setFormulas(act.map((s, i) => [`=COUNTIFS(${base},${perF},${rO('J')},$A${55 + i},${rO('U')},${STB})`]));
  sh.getRange(55, 3, 5, 1).setFormulas(act.map((s, i) => [`=IFERROR(B${55 + i}/$B$60,0)`]));
  sh.getRange('A60').setValue('Total Order Aktif'); sh.getRange('B60').setFormula('=SUM(B55:B59)'); sh.getRange('C60').setFormula('=IF(B60>0,1,0)');
  sh.getRange('A61').setValue('Dibatalkan (dipisahkan dari order aktif)');
  sh.getRange('B61').setFormula(`=COUNTIFS(${base},${perF},${rO('J')},"Dibatalkan",${rO('U')},${STB})`);
  sh.getRange('C55:C60').setNumberFormat('0.0%'); sh.getRange('B55:B61').setNumberFormat('0');
  sh.getRange('A55:C61').setBackground('#FFFFFF'); sh.getRange('A60:C61').setFontWeight('bold');
  sh.getRange('A61:C61').setFontColor('#666666');
  sh.insertChart(sh.newChart().setChartType(Charts.ChartType.PIE).addRange(sh.getRange('A54:B59')).setNumHeaders(1)
    .setPosition(54, 5, 0, 0).setOption('title', 'Komposisi Order Aktif').setOption('width', 520).setOption('height', 250)
    .setOption('pieHole', 0.45).setOption('colors', ['#9E9E9E', W.ORANGE, '#F2C94C', '#8E6BBE', W.GREEN])
    .setOption('legend', { position: 'right' }).build());

  // --- analitik pelanggan ---
  bar(68, 'ANALITIK PELANGGAN (semua periode)', false);
  const blk = (col, title, cols, cond, fmt) => {
    sh.getRange(69, col).setValue(title).setFontWeight('bold');
    sh.getRange(70, col).setFormula(`=IFERROR(ARRAY_CONSTRAIN(SORT(FILTER(CHOOSECOLS(Pelanggan!$A$2:$J$${CM},${cols[0]},${cols[1]}),${rPl('A')}<>"",${cond}),2,FALSE),5,2),"Belum ada data")`);
    sh.getRange(70, col + 1, 5, 1).setNumberFormat(fmt);
  };
  blk(1, 'Order terbanyak', [2, 6], `${rPl('F')}>0`, '0');
  blk(4, 'Nilai order terbesar', [2, 7], `${rPl('G')}>0`, RP);
  blk(7, 'Pelanggan dengan piutang', [2, 9], `${rPl('I')}>0`, RP);
  sh.getRange('A70:H74').setBackground('#FFFFFF');
  sh.getRange('A76').setValue('Rata-rata nilai order (periode terpilih)').setFontWeight('bold');
  sh.getRange('E76').setFormula('=IFERROR($C$12/$A$9,0)').setNumberFormat(RP).setFontWeight('bold');

  // --- daftar pekerjaan terbuka ---
  bar(78, 'PEKERJAAN BELUM SELESAI (urut deadline · ikut filter Jenis Desain & Pelanggan)', false);
  sh.getRange('A79:G79').setValues([['ID Order', 'Pelanggan', 'Proyek', 'Deadline', 'Prioritas', 'Status', 'Terlambat']])
    .setBackground(W.CHAR).setFontColor(W.GOLD).setFontWeight('bold');
  sh.getRange('A80').setFormula(`=IFERROR(SORT(FILTER(CHOOSECOLS(Orderan!$A$2:$Z$${OM},1,4,5,9,11,10,23),${rO('A')}<>"",${rO('Q')}<>"Diarsipkan",${rO('J')}<>"Selesai",${rO('J')}<>"Dibatalkan",((${JNS}="<>§")+(${rO('F')}=${JNS})>0),((${PEL}="<>§")+(${rO('D')}=${PEL})>0)),4,TRUE),"Tidak ada pekerjaan terbuka")`);
  sh.getRange('D80:D130').setNumberFormat(TGL);
  cf_(sh, 'G80:G130', 'Ya', '#FBE0DE', '#B02A26');
  const r = sh.getConditionalFormatRules();
  r.push(SpreadsheetApp.newConditionalFormatRule().whenTextStartsWith('⚠').setBackground('#FBE0DE').setFontColor('#B02A26').setRanges([sh.getRange('A3:M3')]).build());
  r.push(SpreadsheetApp.newConditionalFormatRule().whenTextStartsWith('✔').setBackground('#D9F2E3').setFontColor('#1B6B3A').setRanges([sh.getRange('A3:M3')]).build());
  sh.setConditionalFormatRules(r);
}

// ============================ DATA CONTOH / RESET ========================
function isiDataContoh_() {
  const ss = SpreadsheetApp.getActive();
  const sO = ss.getSheetByName('Orderan'), sP = ss.getSheetByName('Pelanggan');
  if (!sO || !sP) { alert_('Jalankan setup() terlebih dahulu.'); return; }
  const used = (s, n) => s.getRange(2, 1, n - 1, 1).getValues().some(r => r[0] !== '');
  if (used(sO, OM) || used(sP, CM)) { alert_('Sheet Orderan/Pelanggan sudah berisi data. Kosongkan dulu lewat menu Apps Orderan → Kosongkan Semua Data.'); return; }

  const T = (y, m, d) => new Date(y, m - 1, d);
  const today = new Date(); today.setHours(0, 0, 0, 0);
  const plus = n => new Date(today.getTime() + n * 86400000);

  // Pelanggan
  const cust = [
    ['Budi Santoso', '081234500001', T(2025, 11, 1), 'Klub Futsal Garuda', 'Aktif'],
    ['Sari Wulandari', '081234500002', T(2025, 12, 1), 'Warung Sari Rasa', 'Aktif'],
    ['Andi Pratama', '081234500003', T(2026, 3, 1), 'EO Nusantara', 'Aktif'],
    ['Dewi Lestari', '081234500004', T(2026, 9, 15), 'Belum pernah order (uji pelanggan tanpa order)', 'Aktif']
  ];
  const cid = cust.map(() => nextId_('PLG', 'PLG-', 4));
  sP.getRange(2, 1, cust.length, 1).setValues(cid.map(x => [x]));
  sP.getRange(2, 2, cust.length, 4).setValues(cust.map(c => [c[0], c[1], c[2], c[3]]));
  sP.getRange(2, 10, cust.length, 1).setValues(cust.map(c => [c[4]]));

  // Order: [tglOrder, idxPelanggan, proyek, jenis, brief, harga, deadline, status, prioritas, catatan, tglSelesai, dlBayar, biayaBatal, tglBatal]
  const od = [
    [T(2025, 11, 20), 0, 'Logo Klub Futsal', 'Logo', 'Logo tim, 2 revisi', 750000, T(2025, 11, 30), 'Selesai', 'Normal', '', T(2025, 11, 28), '', '', ''],
    [T(2025, 12, 28), 1, 'Banner Tahun Baru', 'Banner / Spanduk', 'Ukuran 3x1 m', 400000, T(2026, 1, 2), 'Selesai', 'Normal', 'Order 2025, selesai 2026', T(2026, 1, 3), '', '', ''],
    [T(2026, 1, 15), 0, 'Jersey Futsal Garuda', 'Jersey', 'Depan, belakang, lengan', '', T(2026, 2, 1), 'Selesai', 'Tinggi', 'Memakai DetailOrder', T(2026, 2, 5), '', '', ''],
    [T(2026, 3, 10), 1, 'Menu Warung', 'Poster', 'Menu A3', 500000, T(2026, 3, 20), 'Selesai', 'Normal', 'Selesai tapi belum lunas', T(2026, 3, 25), T(2026, 4, 1), '', ''],
    [T(2026, 4, 5), 2, 'Poster Konser', 'Poster', 'Dibatalkan klien', 900000, T(2026, 4, 15), 'Dibatalkan', 'Normal', 'Biaya batal 100rb, sisa DP direfund', '', '', 100000, T(2026, 4, 18)],
    [T(2026, 5, 12), 0, 'Kaos Komunitas', 'Jersey', 'Desain kaos', 600000, T(2026, 5, 25), 'Sedang Dikerjakan', 'Tinggi', 'Lunas sebelum selesai, terlambat kerja', '', '', '', ''],
    [T(2026, 6, 1), 2, 'Paket Konten Sosmed', 'Konten Sosial Media', '12 feed', 1200000, T(2026, 6, 15), 'Selesai', 'Normal', 'Ada pembayaran Void', T(2026, 6, 14), T(2026, 7, 1), '', ''],
    [T(2026, 8, 20), 1, 'Brosur Promo', 'Poster', 'Brosur A5', 350000, T(2026, 9, 1), 'Menunggu Konfirmasi', 'Normal', 'Tanpa pembayaran sama sekali', '', '', '', ''],
    [T(2026, 10, 5), 0, 'Kemasan Produk', 'Kemasan', 'Box 10x10', 800000, plus(10), 'Belum Dikerjakan', 'Tinggi', '', '', '', '', ''],
    [T(2026, 10, 20), 2, 'Undangan Pernikahan', 'Undangan', 'Digital + cetak', 300000, plus(5), 'Sedang Dikerjakan', 'Urgent', '', '', '', '', ''],
    [T(2026, 10, 22), 1, 'Revisi Logo Warung', 'Logo', 'Revisi warna', 150000, T(2026, 10, 26), 'Selesai', 'Normal', 'Sengaja kelebihan bayar (uji peringatan)', T(2026, 10, 25), '', '', '']
  ];
  const oid = od.map(r => nextId_('ORD-' + r[0].getFullYear(), 'ORD-' + r[0].getFullYear() + '-', 4));
  const n = od.length;
  sO.getRange(2, 1, n, 3).setValues(od.map((r, i) => [oid[i], r[0], cid[r[1]]]));
  sO.getRange(2, 5, n, 13).setValues(od.map(r => [r[2], r[3], r[4], r[5], r[6], r[7], r[8], r[9], r[10], r[11], r[12], r[13], 'Aktif']));
  sO.getRange(2, 26, n, 1).setValues(od.map(() => [new Date()]));

  // DetailOrder untuk order ke-3 (indeks 2)
  const items = [['Desain Jersey Depan', 1, 300000, 'Selesai', ''], ['Desain Jersey Belakang', 1, 200000, 'Selesai', ''], ['Desain Lengan', 2, 75000, 'Selesai', 'Kiri dan kanan']];
  const sD = ss.getSheetByName('DetailOrder');
  sD.getRange(2, 1, 3, 5).setValues(items.map(it => [nextId_('DTL', 'DTL-', 4), oid[2], it[0], it[1], it[2]]));
  sD.getRange(2, 7, 3, 2).setValues(items.map(it => [it[3], it[4]]));

  // Pembayaran: [idxOrder, tanggal, nominal, metode, keterangan, referensi, jenis, status]
  const py = [
    [0, T(2025, 11, 20), 300000, 'Transfer Bank', 'DP', 'TRX-001', 'Pembayaran', 'Valid'],
    [0, T(2025, 11, 28), 450000, 'QRIS', 'Pelunasan', 'TRX-002', 'Pembayaran', 'Valid'],
    [1, T(2025, 12, 28), 400000, 'Tunai', 'Lunas di muka', '', 'Pembayaran', 'Valid'],
    [2, T(2026, 1, 15), 300000, 'Transfer Bank', 'DP', 'TRX-003', 'Pembayaran', 'Valid'],
    [2, T(2026, 2, 5), 350000, 'Transfer Bank', 'Pelunasan', 'TRX-004', 'Pembayaran', 'Valid'],
    [3, T(2026, 3, 10), 250000, 'QRIS', 'DP', 'TRX-005', 'Pembayaran', 'Valid'],
    [4, T(2026, 4, 5), 450000, 'Transfer Bank', 'DP', 'TRX-006', 'Pembayaran', 'Valid'],
    [4, T(2026, 4, 20), 350000, 'Transfer Bank', 'Refund pembatalan', 'RF-001', 'Refund', 'Valid'],
    [5, T(2026, 5, 12), 600000, 'E-Wallet', 'Lunas sebelum selesai', 'TRX-007', 'Pembayaran', 'Valid'],
    [6, T(2026, 6, 1), 600000, 'Transfer Bank', 'DP', 'TRX-008', 'Pembayaran', 'Valid'],
    [6, T(2026, 6, 14), 500000, 'QRIS', 'Pembayaran tahap 2', 'TRX-009', 'Pembayaran', 'Valid'],
    [6, T(2026, 6, 14), 100000, 'QRIS', 'Salah input (di-void)', 'TRX-009', 'Pembayaran', 'Void'],
    [8, T(2026, 10, 5), 200000, 'Transfer Bank', 'DP', 'TRX-010', 'Pembayaran', 'Valid'],
    [10, T(2026, 10, 25), 150000, 'QRIS', 'Lunas', 'TRX-011', 'Pembayaran', 'Valid'],
    [10, T(2026, 10, 25), 20000, 'QRIS', 'Input ganda (uji peringatan)', 'TRX-011', 'Pembayaran', 'Valid']
  ];
  const sB = ss.getSheetByName('Pembayaran');
  sB.getRange(2, 1, py.length, 9).setValues(py.map(r => [nextId_('PAY', 'PAY-', 6), oid[r[0]], r[1], r[2], r[3], r[4], r[5], r[6], r[7]]));

  // Invoice contoh
  const sI = ss.getSheetByName('Invoice');
  sI.getRange(2, 1, 2, 3).setValues([2, 3].map(i => [nextId_('INV-' + od[i][0].getFullYear(), 'INV-' + od[i][0].getFullYear() + '-', 4), oid[i], od[i][0]]));
  sI.getRange(2, 9, 2, 1).setValues([['Contoh invoice lunas'], ['Contoh invoice jatuh tempo']]);

  refreshFilterLists_(ss);
  log_('Data Contoh', 'Sistem', '', '', '', 'Data contoh dimuat');
  alert_('Data contoh dimuat: 4 pelanggan, 11 order, 15 pembayaran. Buka sheet Dashboard dan bandingkan dengan angka harapan.');
}

function kosongkanData_() {
  let ui; try { ui = SpreadsheetApp.getUi(); } catch (e) { return; }
  if (ui.alert('Kosongkan semua data', 'Semua data Pelanggan, Orderan, DetailOrder, Pembayaran, Invoice akan DIHAPUS dan counter ID direset. ActivityLogs dipertahankan. Gunakan hanya untuk membersihkan data contoh. Lanjutkan?', ui.ButtonSet.YES_NO) !== ui.Button.YES) return;
  const ss = SpreadsheetApp.getActive();
  Object.keys(INPUT_COLS).forEach(n => {
    const sh = ss.getSheetByName(n);
    INPUT_COLS[n].forEach(c => sh.getRange(2, c, MAXR[n] - 1, 1).clearContent());
  });
  ss.getSheetByName('Pengaturan').getRange('Q2:R60').clearContent();
  refreshFilterLists_(ss);
  log_('Kosongkan', 'Sistem', '', '', '', 'Semua data input dikosongkan');
  toast_('Data dikosongkan.');
}

// ================================ DIAGNOSA ===============================
/** Memindai semua sheet, lalu menulis ringkasan sel error ke sheet "Diagnosa". */
function diagnosa_() {
  const ss = SpreadsheetApp.getActive();
  const re = /^#(ERROR!|REF!|NAME\?|VALUE!|N\/A|DIV\/0!|NUM!)/;
  const out = [['Sheet', 'Kolom', 'Jumlah sel error', 'Contoh sel', 'Jenis error', 'Rumus contoh']];
  ss.getSheets().forEach(sh => {
    if (sh.getName() === 'Diagnosa') return;
    const rg = sh.getDataRange(), vals = rg.getValues(), fs = rg.getFormulas(), seen = {};
    for (let r = 0; r < vals.length; r++) {
      for (let c = 0; c < vals[r].length; c++) {
        const v = vals[r][c];
        if (typeof v === 'string' && re.test(v)) {
          if (!seen[c]) seen[c] = { n: 0, cell: sh.getRange(r + 1, c + 1).getA1Notation(), err: v, f: fs[r][c] };
          seen[c].n++;
        }
      }
    }
    Object.keys(seen).forEach(k => {
      const s = seen[k], col = sh.getRange(1, Number(k) + 1).getA1Notation().replace(/\d/g, '');
      out.push([sh.getName(), col, s.n, s.cell, s.err, s.f]);
    });
  });
  if (out.length === 1) out.push(['(tidak ada sel error ditemukan)', '', '', '', '', '']);
  const d = ss.getSheetByName('Diagnosa') || ss.insertSheet('Diagnosa');
  d.clear();
  d.getRange(1, 1, out.length, 6).setNumberFormat('@').setValues(out);
  d.getRange('A1:F1').setFontWeight('bold').setBackground(W.CHAR).setFontColor(W.GOLD);
  d.setColumnWidths(1, 5, 130); d.setColumnWidth(6, 700);
  d.activate();
  alert_('Diagnosa selesai: ' + (out.length - 1) + ' kelompok error. Lihat sheet Diagnosa.');
}

// ============================ CETAK INVOICE ==============================
/**
 * Sheet "CetakInvoice": invoice otomatis per pelanggan + periode (bulan/tahun).
 * Isi: order BELUM LUNAS (Sisa Piutang > 0) menurut Tanggal Order.
 * Pilih Pelanggan/Bulan/Tahun di panel kanan (H3:H5). Data bank & pesan penutup
 * diambil dari sheet Pengaturan (T8:U11). Area cetak = kolom A:E.
 */
function buildCetakInvoice_(ss) {
  const sh = ensureSheet_(ss, 'CetakInvoice');
  const keep = sh.getRange('H3:H5').getValues().map(r => r[0]);
  sh.setConditionalFormatRules([]);
  ensureRows_(sh, 230);
  const all = sh.getRange(1, 1, sh.getMaxRows(), sh.getMaxColumns());
  all.breakApart(); all.clear(); all.clearDataValidations();
  all.setBackground('#FFFFFF').setFontFamily('Arial').setFontSize(10).setVerticalAlignment('top');
  sh.setHiddenGridlines(true);
  [20, 110, 340, 140, 20, 30, 210, 230].forEach((w, i) => sh.setColumnWidth(i + 1, w));

  // --- badan invoice (kolom A:E, area cetak) ---
  sh.getRange('B2:D2').merge();
  sh.getRange('B2').setFormula('="INVOICE "&UPPER(Pengaturan!$U$2)').setFontSize(22).setFontWeight('bold');
  sh.setRowHeight(2, 44);
  sh.getRange('B4').setValue('Pelanggan:').setFontWeight('bold');
  sh.getRange('C4').setFormula('=IF($H$3="","(belum dipilih)",$H$3)');
  sh.getRange('B5').setValue('Periode:').setFontWeight('bold');
  sh.getRange('C5').setFormula('=IF($H$7=0,"Tahun "&$H$8,INDEX({' + BULAN.map(b => '"' + b + '"').join(',') + '},$H$7)&" "&$H$8)');
  sh.getRange('B7:D7').setBorder(null, null, true, null, null, null, '#999999', SpreadsheetApp.BorderStyle.SOLID);
  sh.getRange('B9:D9').setValues([['Tanggal', 'Nama Order', 'Harga']]).setFontWeight('bold').setHorizontalAlignment('center')
    .setBorder(null, null, true, null, null, null, '#999999', SpreadsheetApp.BorderStyle.SOLID);
  sh.setRowHeight(9, 28);

  // --- panel pengaturan (kolom G:H, TIDAK ikut tercetak) ---
  sh.getRange('G2:H2').merge().setValue('PENGATURAN INVOICE').setBackground(W.CHAR).setFontColor(W.GOLD).setFontWeight('bold');
  [['Pelanggan', 3], ['Bulan', 4], ['Tahun', 5]].forEach(x => sh.getRange(x[1], 7).setValue(x[0]).setFontWeight('bold'));
  const defs = ['', 'Bulan ini', 'Tahun ini'];
  sh.getRange('H3:H5').setValues(keep.map((v, i) => [v === '' ? defs[i] : v]))
    .setBorder(true, true, true, true, true, true, W.GOLD, SpreadsheetApp.BorderStyle.SOLID_MEDIUM).setFontWeight('bold');
  const dv = a1 => SpreadsheetApp.newDataValidation().requireValueInRange(ss.getRange(a1), true).setAllowInvalid(false).build();
  sh.getRange('H3').setDataValidation(dv('Pengaturan!$O$3:$O$1001'));
  sh.getRange('H4').setDataValidation(dv('Pengaturan!$K$2:$K$30'));
  sh.getRange('H5').setDataValidation(dv('Pengaturan!$J$2:$J$30'));
  sh.getRange('G6').setValue('Hitungan otomatis (jangan diubah):').setFontColor('#9A9A9A').setFontSize(9);

  const base = `${rO('A')},"<>",${rO('Q')},"<>Diarsipkan",${rO('D')},$H$15,${rO('T')},">0",${rO('B')},">="&$H$9,${rO('B')},"<"&$H$10`;
  const calc = [
    ['Bulan efektif (0 = semua)', `=IF($H$4="Bulan ini",MONTH(TODAY()),IF(OR($H$4="Semua",$H$4=""),0,MATCH($H$4,{${BULAN.map(b => '"' + b + '"').join(',')}},0)))`],
    ['Tahun efektif', '=IF(OR($H$5="Tahun ini",$H$5=""),YEAR(TODAY()),$H$5)'],
    ['Awal periode', '=IF($H$7=0,DATE($H$8,1,1),DATE($H$8,$H$7,1))'],
    ['Akhir periode (eksklusif)', '=IF($H$7=0,DATE($H$8+1,1,1),DATE($H$8,$H$7+1,1))'],
    ['Total tagihan', `=SUMIFS(${rO('R')},${base})`],
    ['Sudah dibayar', `=SUMIFS(${rO('S')},${base})`],
    ['Sisa tagihan', `=SUMIFS(${rO('T')},${base})`],
    ['Jumlah order', `=COUNTIFS(${rO('A')},"<>",${rO('Q')},"<>Diarsipkan",${rO('D')},$H$15,${rO('B')},">="&$H$9,${rO('B')},"<"&$H$10,${rO('T')},">0")+COUNTIFS(${rO('A')},"<>",${rO('Q')},"<>Diarsipkan",${rO('D')},$H$15,${rO('B')},">="&$H$9,${rO('B')},"<"&$H$10,${rO('R')},0)`],
    ['Kriteria pelanggan', '=IF($H$3="","§§§",$H$3)']
  ];
  calc.forEach((c, i) => { sh.getRange(7 + i, 7).setValue(c[0]); sh.getRange(7 + i, 8).setFormula(c[1]); });
  sh.getRange('G7:H15').setFontColor('#9A9A9A').setFontSize(9);
  sh.getRange('H9:H10').setNumberFormat(TGL); sh.getRange('H11:H13').setNumberFormat(RP);
  sh.getRange('G17:H17').merge().setValue('Cara kirim: menu Apps Orderan → Ekspor Invoice ke PDF, lalu kirim file PDF-nya ke pelanggan.')
    .setWrap(true).setFontColor('#555555');
  sh.setRowHeight(17, 48);

  // --- isi tabel + total + info pembayaran: satu rumus dinamis mulai B10 ---
  const arr = `{${rO('B')},${rO('E')},${rO('R')}}`;
  const cond = `(${rO('A')}<>"")*(${rO('Q')}<>"Diarsipkan")*(${rO('D')}=$H$15)*(((${rO('T')}>0)+(${rO('R')}=0))>0)*(${rO('B')}>=$H$9)*(${rO('B')}<$H$10)`;
  const foot = `FILTER({"","","";"","TOTAL TAGIHAN:",$H$11;"","Sudah dibayar:",$H$12;"","SISA TAGIHAN:",$H$13;"","","";"","PEMBAYARAN","";"","Bank: "&Pengaturan!$U$8,"";"","DANA: "&Pengaturan!$U$9,"";"","a.n. "&Pengaturan!$U$10,"";"","","";"",Pengaturan!$U$11,""},{TRUE;TRUE;$H$12>0;$H$12>0;TRUE;TRUE;Pengaturan!$U$8<>"";Pengaturan!$U$9<>"";Pengaturan!$U$10<>"";TRUE;Pengaturan!$U$11<>""})`;
  sh.getRange('B10').setFormula(`=IF($H$3="",{"","Pilih pelanggan pada sel H3 (panel kanan)",""},IF($H$14=0,{"","Tidak ada tagihan belum lunas pada periode ini",""},{SORT(FILTER(${arr},${cond}),1,TRUE);${foot}}))`);
  sh.getRange('B10:B230').setNumberFormat(TGL).setHorizontalAlignment('left');
  sh.getRange('C10:C230').setWrap(true);
  sh.getRange('D10:D230').setNumberFormat(RP).setHorizontalAlignment('right');
  sh.setConditionalFormatRules([SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied('=OR(LEFT($C10,5)="TOTAL",LEFT($C10,4)="SISA",$C10="PEMBAYARAN")')
    .setBold(true).setRanges([sh.getRange('B10:D230')]).build()]);
}

/**
 * Membuat invoice sebagai Google Docs + PDF, menyimpan keduanya di Drive,
 * lalu menulis URL PDF ke kolom Link Invoice pada sheet Invoice.
 * Sumber pilihan: CetakInvoice!H3:H5. Baris yang ditagihkan mengikuti
 * filter CetakInvoice (pelanggan, periode, order aktif, sisa tagihan > 0).
 */
function eksporInvoicePdf_() {
  const ss = SpreadsheetApp.getActive();
  const cetak = ss.getSheetByName('CetakInvoice');
  const orders = ss.getSheetByName('Orderan');
  const invoice = ss.getSheetByName('Invoice');
  const settings = ss.getSheetByName('Pengaturan');

  if (!cetak || !orders || !invoice || !settings) {
    alert_('Jalankan setup() terlebih dahulu.');
    return;
  }

  SpreadsheetApp.flush();
  const pelanggan = String(cetak.getRange('H3').getDisplayValue()).trim();
  if (!pelanggan) {
    alert_('Pilih pelanggan di CetakInvoice!H3 terlebih dahulu.');
    return;
  }
  if (Number(cetak.getRange('H14').getValue()) === 0) {
    alert_('Tidak ada tagihan belum lunas untuk pelanggan/periode ini.');
    return;
  }

  const periode = String(cetak.getRange('C5').getDisplayValue());
  const mulai = cetak.getRange('H9').getValue();
  const akhir = cetak.getRange('H10').getValue();
  if (!(mulai instanceof Date) || !(akhir instanceof Date)) {
    alert_('Periode invoice belum valid. Periksa pilihan bulan dan tahun di CetakInvoice.');
    return;
  }

  // Baca data order: A:Z. Kolom yang digunakan mengikuti struktur Setup.gs.
  const lastOrder = orders.getLastRow();
  if (lastOrder < 2) {
    alert_('Belum ada data order.');
    return;
  }
  const rawOrders = orders.getRange(2, 1, lastOrder - 1, 26).getValues();
  const items = [];
  rawOrders.forEach(r => {
    const orderId = String(r[0] || '').trim();     // A: ID Order
    const tanggal = r[1];                           // B: Tanggal Order
    const namaPelanggan = String(r[3] || '').trim();// D: Nama Pelanggan (formula)
    const proyek = String(r[4] || '').trim();       // E: Nama/Judul Proyek
    const total = Number(r[17]) || 0;               // R: Total Tagihan
    const dibayar = Number(r[18]) || 0;             // S: Total Pembayaran
    const sisa = Number(r[19]) || 0;                // T: Sisa Piutang
    const statusData = String(r[16] || 'Aktif');    // Q: Status Data
    if (!orderId || !(tanggal instanceof Date)) return;
    if (namaPelanggan !== pelanggan || statusData === 'Diarsipkan') return;
    if (tanggal < mulai || tanggal >= akhir || (sisa <= 0 && total !== 0)) return;
    items.push({ orderId, tanggal, proyek: proyek || '(Tanpa nama order)', total, dibayar, sisa });
  });
  items.sort((a, b) => a.tanggal - b.tanggal);
  if (!items.length) {
    alert_('Tidak ditemukan order yang memenuhi filter invoice. Periksa pelanggan, periode, dan sisa tagihan.');
    return;
  }

  const rupiah = n => 'Rp ' + Math.round(Number(n) || 0).toLocaleString('id-ID');
  const tgl = d => Utilities.formatDate(d, ss.getSpreadsheetTimeZone() || 'Asia/Jakarta', 'dd/MM/yyyy');
  const safeName = ('Invoice ' + pelanggan + ' - ' + periode).replace(/[\\\/:*?"<>|]/g, '-');
  const folderIter = DriveApp.getFoldersByName('Invoice Orderan');
  const folder = folderIter.hasNext() ? folderIter.next() : DriveApp.createFolder('Invoice Orderan');

  // Buat dokumen sumber.
  const doc = DocumentApp.create(safeName);
  const body = doc.getBody();
  body.clear();
  body.setMarginTop(42).setMarginBottom(42).setMarginLeft(48).setMarginRight(48);

  const title = body.appendParagraph('INVOICE ORDERDESAIN');
  title.setHeading(DocumentApp.ParagraphHeading.TITLE);
  title.editAsText().setFontFamily('Arial').setFontSize(21).setBold(true);
  title.setSpacingAfter(10);

  const p = body.appendParagraph('Pelanggan: ' + pelanggan);
  p.editAsText().setFontFamily('Arial').setFontSize(10); p.setSpacingAfter(3);
  const per = body.appendParagraph('Periode: ' + periode);
  per.editAsText().setFontFamily('Arial').setFontSize(10); per.setSpacingAfter(12);

  const table = body.appendTable();
  const header = table.appendTableRow();
  ['Tanggal', 'Nama Order', 'Harga'].forEach(v => {
    const cell = header.appendTableCell(v);
    cell.setBackgroundColor('#EADFB0');
    cell.editAsText().setBold(true).setFontFamily('Arial').setFontSize(9);
  });
  items.forEach(item => {
    const row = table.appendTableRow();
    [tgl(item.tanggal), item.proyek, rupiah(item.total)].forEach((v, i) => {
      const cell = row.appendTableCell(String(v));
      cell.editAsText().setFontFamily('Arial').setFontSize(9);
      if (i === 2) cell.getChild(0).asParagraph().setAlignment(DocumentApp.HorizontalAlignment.RIGHT);
    });
  });

  const totalTagihan = items.reduce((sum, x) => sum + x.total, 0);
  const totalDibayar = items.reduce((sum, x) => sum + x.dibayar, 0);
  const totalSisa = items.reduce((sum, x) => sum + x.sisa, 0);
  body.appendParagraph('').setSpacingAfter(2);
  const totalP = body.appendParagraph('TOTAL TAGIHAN:  ' + rupiah(totalTagihan));
  totalP.editAsText().setFontFamily('Arial').setFontSize(11).setBold(true); totalP.setSpacingBefore(8).setSpacingAfter(5);
  const bayarP = body.appendParagraph('Sudah dibayar:  ' + rupiah(totalDibayar));
  bayarP.editAsText().setFontFamily('Arial').setFontSize(10); bayarP.setSpacingAfter(5);
  const sisaP = body.appendParagraph('SISA TAGIHAN:  ' + rupiah(totalSisa));
  sisaP.editAsText().setFontFamily('Arial').setFontSize(11).setBold(true); sisaP.setSpacingAfter(14);

  const payTitle = body.appendParagraph('PEMBAYARAN');
  payTitle.editAsText().setFontFamily('Arial').setFontSize(10).setBold(true); payTitle.setSpacingAfter(6);
  const paymentLines = [
    settings.getRange('U8').getDisplayValue() ? 'Bank: ' + settings.getRange('U8').getDisplayValue() : '',
    settings.getRange('U9').getDisplayValue() ? 'DANA: ' + settings.getRange('U9').getDisplayValue() : '',
    settings.getRange('U10').getDisplayValue() ? 'a.n. ' + settings.getRange('U10').getDisplayValue() : ''
  ].filter(Boolean);
  paymentLines.forEach(line => { const p = body.appendParagraph(line); p.editAsText().setFontFamily('Arial').setFontSize(9); p.setSpacingAfter(2); });
  const closing = settings.getRange('U11').getDisplayValue();
  if (closing) {
    body.appendParagraph('').setSpacingAfter(2);
    { const p = body.appendParagraph(closing); p.editAsText().setFontFamily('Arial').setFontSize(9); p.setSpacingBefore(8); }
  }
  body.appendParagraph('Nomor referensi order: ' + items.map(x => x.orderId).join(', '))
    .setSpacingBefore(14).editAsText().setFontFamily('Arial').setFontSize(8).setForegroundColor('#777777');

  doc.saveAndClose();

  // Simpan dokumen sumber dan PDF dalam folder yang sama.
  const docFile = DriveApp.getFileById(doc.getId());
  docFile.moveTo(folder);
  const pdfBlob = docFile.getAs(MimeType.PDF).setName(safeName + '.pdf');
  const pdfFile = folder.createFile(pdfBlob);
  const pdfUrl = pdfFile.getUrl();

  // Tautkan PDF ke semua baris Invoice untuk order yang tercakup.
  // Buat baris invoice baru bila order belum pernah dicatat di sheet Invoice.
  const invLast = Math.max(invoice.getLastRow(), 1);
  const invRows = invLast >= 2 ? invoice.getRange(2, 1, invLast - 1, 9).getValues() : [];
  const rowByOrder = {};
  invRows.forEach((r, i) => {
    const oid = String(r[1] || '').trim();
    if (oid && !rowByOrder[oid]) rowByOrder[oid] = i + 2;
  });

  items.forEach(item => {
    let rowNum = rowByOrder[item.orderId];
    if (!rowNum) {
      rowNum = Math.max(invoice.getLastRow() + 1, 2);
      if (rowNum > invoice.getMaxRows()) invoice.insertRowsAfter(invoice.getMaxRows(), rowNum - invoice.getMaxRows());
      const dateForId = new Date();
      const invoiceId = nextId_('INV-' + dateForId.getFullYear(), 'INV-' + dateForId.getFullYear() + '-', 4);
      invoice.getRange(rowNum, 1, 1, 3).setValues([[invoiceId, item.orderId, dateForId]]);
      rowByOrder[item.orderId] = rowNum;
    }
    invoice.getRange(rowNum, 8).setFormula('=HYPERLINK("' + pdfUrl + '","Buka PDF Invoice")');
  });

  log_('Ekspor Invoice PDF', 'Invoice', items.map(x => x.orderId).join(', '), '', pdfUrl, safeName);
  const html = HtmlService.createHtmlOutput(
    '<div style="font-family:Arial,sans-serif;padding:8px">' +
    '<p>Invoice PDF berhasil dibuat dan disimpan di folder <b>Invoice Orderan</b>.</p>' +
    '<p><a href="' + pdfUrl + '" target="_blank">Buka PDF Invoice</a></p>' +
    '<p><a href="' + docFile.getUrl() + '" target="_blank">Buka dokumen sumber (Google Docs)</a></p>' +
    '<p>Link PDF juga sudah ditulis ke kolom <b>Link Invoice</b> pada sheet Invoice.</p></div>'
  ).setWidth(430).setHeight(210);
  try { SpreadsheetApp.getUi().showModalDialog(html, 'Invoice PDF siap'); }
  catch (e) { Logger.log(pdfUrl); }
}

/**
 * Tambahan untuk Setup.gs agar Index.html bisa dibuka sebagai Web App.
 * Tambahkan isi ini ke Setup.gs (jangan hapus fungsi setup yang lama).
 */
function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('OrderDesain — Apps Orderan')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/**
 * API baca dashboard untuk UI Index.html.
 * Read-only: tidak mengubah data spreadsheet.
 */
function getWebAppDashboardData_(token) {
  requireAdmin_(token);
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const orderSh = ss.getSheetByName('Orderan');
  const customerSh = ss.getSheetByName('Pelanggan');
  const invoiceSh = ss.getSheetByName('Invoice');
  if (!orderSh || !customerSh || !invoiceSh) {
    throw new Error('Sheet Orderan, Pelanggan, atau Invoice belum tersedia. Jalankan setup() terlebih dahulu.');
  }
  const tz = ss.getSpreadsheetTimeZone() || 'Asia/Jakarta';
  const fmtDate = v => v instanceof Date ? Utilities.formatDate(v, tz, 'dd/MM/yyyy') : '';
  const ordersRaw = orderSh.getDataRange().getValues();
  const orders = [];
  let totalBilled = 0, totalPaid = 0, totalDebt = 0;
  const statusCounts = {};
  for (let r = 1; r < ordersRaw.length; r++) {
    const x = ordersRaw[r];
    const id = String(x[0] || '').trim();
    if (!id || String(x[16] || 'Aktif') === 'Diarsipkan') continue;
    const billed = Number(x[17]) || 0, paid = Number(x[18]) || 0, debt = Number(x[19]) || 0;
    const workStatus = String(x[9] || 'Belum Dikerjakan');
    const paymentStatus = String(x[20] || 'Belum Bayar');
    totalBilled += billed; totalPaid += paid; totalDebt += debt;
    statusCounts[workStatus] = (statusCounts[workStatus] || 0) + 1;
    orders.push({id, date: fmtDate(x[1]), customer: String(x[3] || ''), project: String(x[4] || ''), billed, paid, debt, workStatus, paymentStatus});
  }
  orders.sort((a,b) => {
    const aa = a.date.split('/').reverse().join(''), bb = b.date.split('/').reverse().join('');
    return bb.localeCompare(aa);
  });
  const customersRaw = customerSh.getDataRange().getValues();
  const customers = [];
  for (let r=1; r<customersRaw.length; r++) {
    const x=customersRaw[r]; if (!x[0]) continue;
    customers.push({id:String(x[0]), name:String(x[1]||''), whatsapp:String(x[2]||''), orders:Number(x[5])||0, billed:Number(x[6])||0, debt:Number(x[8])||0, status:String(x[9]||'Aktif')});
  }
  const invRaw = invoiceSh.getDataRange().getValues();
  const invoices=[];
  for(let r=1;r<invRaw.length;r++){
    const x=invRaw[r]; if(!x[0]) continue;
    invoices.push({id:String(x[0]),orderId:String(x[1]||''),date:fmtDate(x[2]),billed:Number(x[3])||0,paid:Number(x[4])||0,debt:Number(x[5])||0,status:String(x[6]||''),url:String(x[7]||'')});
  }
  return {totalOrders:orders.length,totalBilled,totalPaid,totalDebt,statusCounts,recentOrders:orders.slice(0,6),orders,customers,invoices};
}

/** Utilitas Web App: cari baris kosong pertama berdasarkan kolom ID. */
function webFirstEmptyRow_(sheet, maxRows) {
  const ids = sheet.getRange(2, 1, maxRows - 1, 1).getDisplayValues();
  for (let i = 0; i < ids.length; i++) if (!String(ids[i][0]).trim()) return i + 2;
  throw new Error('Sheet ' + sheet.getName() + ' sudah mencapai batas baris yang disiapkan.');
}

function webParseDate_(value, fieldName, required) {
  if (!value) {
    if (required) throw new Error(fieldName + ' wajib diisi.');
    return '';
  }
  const m = String(value).match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!m) throw new Error(fieldName + ' tidak valid.');
  return new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]), 12, 0, 0);
}

function webGetOrCreateCustomer_(ss, customerName) {
  const sh = ss.getSheetByName('Pelanggan');
  const name = String(customerName || '').trim();
  if (!name) throw new Error('Nama pelanggan wajib diisi.');
  const last = Math.max(2, sh.getLastRow());
  const rows = sh.getRange(2, 1, Math.max(1, Math.min(last, 1000) - 1), 2).getDisplayValues();
  const wanted = name.toLocaleLowerCase('id-ID');
  for (let i = 0; i < rows.length; i++) {
    if (String(rows[i][1] || '').trim().toLocaleLowerCase('id-ID') === wanted && String(rows[i][0] || '').trim()) {
      return { id: String(rows[i][0]).trim(), created: false };
    }
  }
  const row = webFirstEmptyRow_(sh, 1000);
  const id = nextId_('PLG', 'PLG-', 4);
  sh.getRange(row, 1, 1, 5).setValues([[id, name, '', new Date(), 'Dibuat dari Web App']]);
  sh.getRange(row, 10).setValue('Aktif');
  return { id, created: true };
}

/** Simpan order dari formulir Web App ke sheet yang sudah ada. */
function createWebOrder_(payload) {
  payload = payload || {};
  const lock = LockService.getUserLock();
  lock.waitLock(30000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const orderSh = ss.getSheetByName('Orderan');
    if (!orderSh || !ss.getSheetByName('Pelanggan')) throw new Error('Sheet belum siap. Jalankan setup() terlebih dahulu.');
    const customerName = String(payload.customer || '').trim();
    const project = String(payload.project || '').trim();
    if (!customerName) throw new Error('Nama pelanggan wajib diisi.');
    if (!project) throw new Error('Nama / judul proyek wajib diisi.');
    const price = Number(payload.price || 0);
    if (!Number.isFinite(price) || price < 0) throw new Error('Harga order harus berupa angka nol atau lebih.');
    const orderDate = webParseDate_(payload.orderDate, 'Tanggal order', false) || new Date();
    const deadline = webParseDate_(payload.deadline, 'Deadline', false);
    const customer = webGetOrCreateCustomer_(ss, customerName);
    const row = webFirstEmptyRow_(orderSh, 2000);
    const id = nextId_('ORD-' + orderDate.getFullYear(), 'ORD-' + orderDate.getFullYear() + '-', 4);
    // Tulis hanya kolom input; kolom rumus D dan R:Y tidak ditimpa.
    orderSh.getRange(row, 1, 1, 3).setValues([[id, orderDate, customer.id]]);
    orderSh.getRange(row, 5, 1, 8).setValues([[
      project,
      String(payload.designType || 'Lainnya'),
      String(payload.brief || ''),
      price,
      deadline || '',
      String(payload.workStatus || 'Belum Dikerjakan'),
      String(payload.priority || 'Normal'),
      ''
    ]]);
    orderSh.getRange(row, 17).setValue('Aktif');
    orderSh.getRange(row, 26).setValue(new Date());
    SpreadsheetApp.flush();
    log_('Tambah', 'Orderan', id, '', project, 'Order dibuat dari Web App; pelanggan ' + customer.id);
    return { ok: true, id, customerId: customer.id, customerCreated: customer.created, message: 'Order berhasil disimpan.' };
  } finally {
    lock.releaseLock();
  }
}

/** Catat pembayaran valid sebagai transaksi baru; tidak mengubah transaksi lama. */
function createWebPayment_(payload) {
  payload = payload || {};
  const lock = LockService.getUserLock();
  lock.waitLock(30000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const paymentSh = ss.getSheetByName('Pembayaran');
    const orderSh = ss.getSheetByName('Orderan');
    if (!paymentSh || !orderSh) throw new Error('Sheet belum siap. Jalankan setup() terlebih dahulu.');
    const orderId = String(payload.orderId || '').trim();
    if (!orderId) throw new Error('ID Order wajib diisi.');
    const ids = orderSh.getRange(2, 1, 1999, 1).getDisplayValues().flat();
    const exists = ids.some(x => String(x).trim() === orderId);
    if (!exists) throw new Error('ID Order ' + orderId + ' tidak ditemukan. Periksa ID pada sheet Orderan.');
    const amount = Number(payload.amount);
    if (!Number.isFinite(amount) || amount <= 0) throw new Error('Nominal pembayaran harus lebih dari Rp0.');
    const date = webParseDate_(payload.paymentDate, 'Tanggal pembayaran', true);
    const row = webFirstEmptyRow_(paymentSh, 3000);
    const id = nextId_('PAY', 'PAY-', 6);
    paymentSh.getRange(row, 1, 1, 9).setValues([[
      id, orderId, date, amount,
      String(payload.method || 'Lainnya'),
      String(payload.note || ''),
      '', 'Pembayaran', 'Valid'
    ]]);
    SpreadsheetApp.flush();
    log_('Tambah', 'Pembayaran', id, '', amount, 'Pembayaran dicatat dari Web App untuk ' + orderId);
    return { ok: true, id, message: 'Pembayaran berhasil dicatat.' };
  } finally {
    lock.releaseLock();
  }
}
function perbaruiCetakInvoice_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  buildCetakInvoice_(ss);
  SpreadsheetApp.flush();
  SpreadsheetApp.getUi().alert(
    'Filter invoice berhasil diperbarui. Order Rp0 sekarang dapat ditampilkan.'
  );
}
