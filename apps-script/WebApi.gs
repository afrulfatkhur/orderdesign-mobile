/**
 * WebApi.gs — API tambahan untuk Index.html (ORDERDESAIN).
 * Setup.gs tidak diubah. Autentikasi (requireAdmin_, loginAdmin, dst.) tetap berada di file auth Anda.
 * Hapus data = arsip (Status Data "Diarsipkan"); item detail yang dibuang diberi Status Item "Dibatalkan"
 * sehingga otomatis tidak dihitung oleh rumus Total Tagihan di Setup.gs (kolom R sheet Orderan).
 */
function webRowById_(sh, id, max) {
  const i = sh.getRange(2, 1, max - 1, 1).getDisplayValues().flat().indexOf(String(id).trim());
  return i < 0 ? -1 : i + 2;
}
function webToday_() { return Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy-MM-dd'); }

/** Validasi baris Detail Order. Baris kosong dilewati; selain itu harus valid. Tidak menulis apa pun. */
function webValidateItems_(items) {
  if (!Array.isArray(items)) throw new Error('Format detail order tidak valid.');
  if (items.length > 50) throw new Error('Maksimal 50 item per order.');
  const seen = {}, out = [];
  items.forEach((x, i) => {
    x = x || {};
    const qty = Number(x.qty), price = Number(x.price === '' || x.price == null ? 0 : x.price);
    let name = String(x.name || '').trim();
    if (!name && !(qty > 0) && !(price > 0)) return;
    const n = 'Item baris ' + (i + 1) + ': ';
    if (!name) throw new Error(n + 'nama item wajib diisi.');
    if (name.length > 150) throw new Error(n + 'nama item maksimal 150 karakter.');
    if (!Number.isInteger(qty) || qty < 1) throw new Error(n + 'jumlah harus bilangan bulat ≥ 1.');
    if (!Number.isFinite(price) || price < 0) throw new Error(n + 'harga satuan tidak boleh negatif.');
    if (/^[=+\-@]/.test(name)) name = ' ' + name; // cegah teks dibaca sebagai rumus Sheets
    const id = String(x.id || '').trim();
    if (id) { if (seen[id]) throw new Error(n + 'ID detail ganda.'); seen[id] = 1; }
    out.push({ id, name, qty, price });
  });
  return out;
}
const webSum_ = items => items.reduce((a, x) => a + x.qty * x.price, 0);

/**
 * Sinkronkan baris DetailOrder milik SATU order (pemanggil memegang lock).
 * Item ber-ID diperbarui, item baru ditambah (ID unik via nextId_), item yang dibuang → "Dibatalkan".
 * Semua pemeriksaan dilakukan sebelum penulisan pertama; subtotal (kolom F) tetap rumus sheet.
 */
function webSaveDetails_(orderId, items) {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('DetailOrder');
  if (!sh) throw new Error('Sheet DetailOrder belum ada. Jalankan setup().');
  const data = sh.getRange(2, 1, DM - 1, 8).getValues(), mine = {}, empty = [];
  data.forEach((r, i) => {
    const id = String(r[0]).trim();
    if (!id) empty.push(i + 2);
    else if (String(r[1]).trim() === orderId) mine[id] = i + 2;
  });
  const keep = {};
  items.forEach(x => { if (x.id) { if (!mine[x.id]) throw new Error('Item ' + x.id + ' bukan milik order ' + orderId + '.'); keep[x.id] = 1; } });
  const fresh = items.filter(x => !x.id);
  if (fresh.length > empty.length) throw new Error('Sheet DetailOrder sudah penuh (maks. ' + (DM - 1) + ' baris).');
  items.filter(x => x.id).forEach(x => sh.getRange(mine[x.id], 3, 1, 3).setValues([[x.name, x.qty, x.price]]));
  Object.keys(mine).forEach(id => {
    if (!keep[id] && data[mine[id] - 2][6] !== 'Dibatalkan') sh.getRange(mine[id], 7).setValue('Dibatalkan');
  });
  fresh.forEach((x, i) => {
    const r = empty[i];
    sh.getRange(r, 1, 1, 5).setValues([[nextId_('DTL', 'DTL-', 4), orderId, x.name, x.qty, x.price]]);
    sh.getRange(r, 7).setValue('Belum Dikerjakan');
  });
  SpreadsheetApp.flush();
}

/** Satu request untuk semua data UI (hemat panggilan server). */
function getWebAppData(token) {
  requireAdmin_(token);
  const ss = SpreadsheetApp.getActiveSpreadsheet(), tz = ss.getSpreadsheetTimeZone() || 'Asia/Jakarta';
  const iso = v => v instanceof Date ? Utilities.formatDate(v, tz, 'yyyy-MM-dd') : '';
  const rows = (n, w) => {
    const s = ss.getSheetByName(n);
    if (!s) throw new Error('Sheet ' + n + ' belum ada. Jalankan setup().');
    return s.getRange(2, 1, s.getMaxRows() - 1, w).getValues().filter(r => String(r[0]).trim());
  };
  const det = {};
  rows('DetailOrder', 8).forEach(x => {
    if (x[6] === 'Dibatalkan') return;
    const q = Number(x[3]) || 0, p = Number(x[4]) || 0, k = String(x[1]).trim();
    (det[k] = det[k] || []).push({ id: String(x[0]), name: String(x[2]), qty: q, price: p, sub: q * p });
  });
  const orders = rows('Orderan', 26).filter(x => x[16] !== 'Diarsipkan').map(x => ({
    id: String(x[0]), date: iso(x[1]), cid: String(x[2]), customer: String(x[3]), project: String(x[4]), type: String(x[5]),
    brief: String(x[6]), price: Number(x[7]) || 0, deadline: iso(x[8]), work: String(x[9]), prio: String(x[10]), note: String(x[11]),
    dueDate: iso(x[13]), billed: Number(x[17]) || 0, paid: Number(x[18]) || 0, debt: Number(x[19]) || 0,
    pay: String(x[20]), due: x[21] === 'Ya', late: x[22] === 'Ya', items: det[String(x[0]).trim()] || []
  })).sort((a, b) => b.date.localeCompare(a.date) || b.id.localeCompare(a.id));
  const customers = rows('Pelanggan', 10).map(x => ({ id: String(x[0]), name: String(x[1]), wa: String(x[2]), orders: Number(x[5]) || 0, billed: Number(x[6]) || 0, paid: Number(x[7]) || 0, debt: Number(x[8]) || 0 }));
  const payments = rows('Pembayaran', 11).map(x => ({ id: String(x[0]), orderId: String(x[1]), date: iso(x[2]), amount: Number(x[3]) || 0, method: String(x[4]), note: String(x[5]), kind: String(x[7]), status: String(x[8]), customer: String(x[10]) }))
    .sort((a, b) => b.date.localeCompare(a.date));
  const invoices = rows('Invoice', 3).map(x => ({ id: String(x[0]), orderId: String(x[1]), date: iso(x[2]) }));
  const st = ss.getSheetByName('Pengaturan').getRange('U2:U11').getDisplayValues().flat();
  const cps = ss.getSheetByName('PembayaranPelanggan');
  const als = ss.getSheetByName('AlokasiPembayaran');
  const allocationRows = als && als.getLastRow() > 1 ? als.getRange(2,1,als.getLastRow()-1,6).getValues().filter(r=>r[0]).map(r=>({id:String(r[0]),transactionId:String(r[1]),detailId:String(r[2]),orderId:String(r[3]),date:iso(r[4]),amount:Number(r[5])||0})) : [];
  const customerPayments = cps && cps.getLastRow() > 1 ? cps.getRange(2,1,cps.getLastRow()-1,8).getValues().filter(r=>r[0]).map(r=>({id:String(r[0]),customerId:String(r[1]),customer:String(r[2]),date:iso(r[3]),amount:Number(r[4])||0,method:String(r[5]),note:String(r[6]),status:String(r[7]),allocations:allocationRows.filter(a=>a.transactionId===String(r[0]))})).sort((a,b)=>b.date.localeCompare(a.date)) : [];
  return { orders, customers, payments, customerPayments, invoices,
    settings: { name: st[0], address: st[1], wa: st[2], bank: st[6], dana: st[7], owner: st[8], closing: st[9] } };
}

/** Order baru + WhatsApp + catatan + Detail Order + DP (sebagai transaksi Pembayaran). */
function createWebOrderWithDp(p, token) {
  requireAdmin_(token);
  p = p || {};
  const items = webValidateItems_(p.items || []);
  const price = items.length ? webSum_(items) : Number(p.price) || 0, dp = Number(p.dp) || 0;
  if (!Number.isFinite(price) || price < 0) throw new Error('Harga order harus berupa angka nol atau lebih.');
  if (dp < 0 || dp > price) throw new Error('DP tidak boleh lebih besar dari total order.');
  p.price = price; // Harga Order (kolom H) = total item, jadi tetap konsisten bila detail kelak dikosongkan
  const r = createWebOrder_(p), ss = SpreadsheetApp.getActiveSpreadsheet();
  const pl = ss.getSheetByName('Pelanggan'), wa = String(p.whatsapp || '').trim();
  const pr = webRowById_(pl, r.customerId, 1000);
  if (wa && pr > 0 && !String(pl.getRange(pr, 3).getDisplayValue()).trim()) pl.getRange(pr, 3).setNumberFormat('@').setValue(wa);
  const os = ss.getSheetByName('Orderan'), or = webRowById_(os, r.id, 2000);
  if (or > 0 && p.note) os.getRange(or, 12).setValue(String(p.note));
  let msg = 'Order ' + r.id + ' berhasil disimpan';
  if (items.length) {
    const lock = LockService.getUserLock(); lock.waitLock(30000);
    try { webSaveDetails_(r.id, items); msg += ' dengan ' + items.length + ' item'; }
    catch (e) { r.warn = true; msg = 'Order ' + r.id + ' tersimpan (tagihan memakai total ' + price + '), tetapi rincian item gagal disimpan: ' + e.message + ' Buka Edit untuk mengulang.'; }
    finally { lock.releaseLock(); }
  }
  if (dp > 0) createWebPayment_({ orderId: r.id, amount: dp, paymentDate: p.orderDate || webToday_(), method: p.method || 'Transfer Bank', note: 'DP' });
  r.message = r.warn ? msg : msg + (dp > 0 ? ' beserta DP.' : '.');
  return r;
}

function updateWebOrder(p, token) {
  requireAdmin_(token);
  p = p || {};
  const lock = LockService.getUserLock(); lock.waitLock(30000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet(), sh = ss.getSheetByName('Orderan');
    const row = webRowById_(sh, p.id, 2000);
    if (row < 0) throw new Error('Order ' + p.id + ' tidak ditemukan.');
    const project = String(p.project || '').trim(), items = Array.isArray(p.items) ? webValidateItems_(p.items) : null;
    const price = items && items.length ? webSum_(items) : Number(p.price);
    if (!project) throw new Error('Nama proyek wajib diisi.');
    if (!Number.isFinite(price) || price < 0) throw new Error('Harga harus angka ≥ 0.');
    const order = webParseDate_(p.orderDate, 'Tanggal order', true), dead = webParseDate_(p.deadline, 'Deadline', false);
    const cust = webGetOrCreateCustomer_(ss, p.customer);
    if (items) webSaveDetails_(String(p.id).trim(), items); // detail lebih dulu; gagal = order tidak berubah
    const work = String(p.workStatus || 'Belum Dikerjakan');
    sh.getRange(row, 2).setValue(order);
    sh.getRange(row, 3).setValue(cust.id);
    sh.getRange(row, 5, 1, 8).setValues([[project, String(p.designType || 'Lainnya'), String(p.brief || ''), price, dead, work, String(p.priority || 'Normal'), String(p.note || '')]]);
    const t = new Date(); t.setHours(0, 0, 0, 0);
    if (work === 'Selesai' && sh.getRange(row, 13).getValue() === '') sh.getRange(row, 13).setValue(t);
    if (work === 'Dibatalkan' && sh.getRange(row, 16).getValue() === '') sh.getRange(row, 16).setValue(t);
    sh.getRange(row, 26).setValue(new Date());
    SpreadsheetApp.flush();
    log_('Ubah', 'Orderan', p.id, '', work, 'Diubah dari Web App' + (items ? '; ' + items.length + ' item detail' : ''));
    return { ok: true, message: 'Order ' + p.id + ' diperbarui.' };
  } finally { lock.releaseLock(); }
}

function archiveWebOrder(id, token) {
  requireAdmin_(token);
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Orderan'), row = webRowById_(sh, id, 2000);
  if (row < 0) throw new Error('Order tidak ditemukan.');
  sh.getRange(row, 17).setValue('Diarsipkan'); sh.getRange(row, 26).setValue(new Date());
  log_('Arsip', 'Orderan', id, 'Aktif', 'Diarsipkan', 'Diarsipkan dari Web App');
  return { ok: true, message: 'Order ' + id + ' diarsipkan.' };
}

function voidWebPayment(id, token) {
  requireAdmin_(token);
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Pembayaran'), row = webRowById_(sh, id, 3000);
  if (row < 0) throw new Error('Pembayaran tidak ditemukan.');
  sh.getRange(row, 9).setValue('Void');
  log_('Void Pembayaran', 'Pembayaran', id, 'Valid', 'Void', 'Di-void dari Web App');
  return { ok: true, message: 'Pembayaran ' + id + ' di-void.' };
}

/** Pastikan order punya ID invoice di sheet Invoice (dipakai saat cetak). */
function ensureWebInvoice(orderId, token) {
  requireAdmin_(token);
  const lock = LockService.getUserLock(); lock.waitLock(30000);
  try {
    const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Invoice');
    const ids = sh.getRange(2, 1, 999, 2).getDisplayValues();
    const f = ids.find(r => r[1] === orderId && r[0]);
    if (f) return { id: f[0] };
    const row = webFirstEmptyRow_(sh, 1000), t = new Date(), id = nextId_('INV-' + t.getFullYear(), 'INV-' + t.getFullYear() + '-', 4);
    sh.getRange(row, 1, 1, 3).setValues([[id, orderId, t]]);
    return { id };
  } finally { lock.releaseLock(); }
}

/** API publik untuk mencatat pembayaran; wajib membawa sesi admin. */
function cr3t24NpUrJMNunMMASmhAM953bFGeLXzN7(payload, token) {
  requireAdmin_(token);
  return createWebPayment_(payload);
}