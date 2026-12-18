/**
 * ORDERDESAIN Mobile JSON API.
 * Tambahkan file ini ke project Apps Script yang sama dengan Setup.gs dan WebApi.gs.
 * doGet() yang sudah ada di Setup.gs TIDAK perlu diubah.
 * Deploy sebagai Web App: Execute as Me, akses sesuai kebijakan akun Anda.
 */
// Nama fungsi ini juga menjadi kompatibilitas untuk Index.html versi web yang memanggilnya.
function createWebPaymentAuthenticated(payload, token) {
  requireAdmin_(token);
  payload = payload || {};
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName('Orderan');
  const row = webRowById_(sh, String(payload.orderId || '').trim(), 2000);
  if (row < 0) throw new Error('Order tidak ditemukan.');
  const debt = Number(sh.getRange(row, 20).getValue()) || 0;
  const amount = Number(payload.amount) || 0;
  if (debt <= 0) throw new Error('Order ini sudah lunas.');
  if (amount > debt) throw new Error('Pembayaran melebihi sisa tagihan ' + debt + '.');
  return createWebPayment_(payload);
}

function createMobileCustomer_(payload, token) {
  requireAdmin_(token);
  payload = payload || {};
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const customer = webGetOrCreateCustomer_(ss, payload.name);
  const wa = String(payload.whatsapp || '').trim();
  if (wa) {
    const sh = ss.getSheetByName('Pelanggan');
    const row = webRowById_(sh, customer.id, 1000);
    if (row > 0) sh.getRange(row, 3).setNumberFormat('@').setValue(wa);
  }
  return { id: customer.id, name: String(payload.name).trim(), created: customer.created,
    message: customer.created ? 'Pelanggan berhasil ditambahkan.' : 'Pelanggan sudah terdaftar.' };
}


/** Customer-level FIFO payment. One transaction is allocated to oldest unpaid detail lines. */
function ensureCustomerPaymentSheets_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const defs = {
    'PembayaranPelanggan': ['ID Transaksi','ID Pelanggan','Nama Pelanggan','Tanggal','Nominal','Metode','Catatan','Status'],
    'AlokasiPembayaran': ['ID Alokasi','ID Transaksi','ID Detail','ID Order','Tanggal Bayar','Nominal Alokasi'],
    'InvoicePeriode': ['ID Snapshot','ID Pelanggan','Nama Pelanggan','Periode','Tanggal Snapshot','ID Detail','ID Order','Nama Proyek','Nama Desain','Qty','Harga Satuan','Subtotal','Dibayar s.d. Periode','Sisa s.d. Periode','Status']
  };
  Object.keys(defs).forEach(name => {
    let sh = ss.getSheetByName(name);
    if (!sh) sh = ss.insertSheet(name);
    if (sh.getLastRow() === 0) sh.getRange(1,1,1,defs[name].length).setValues([defs[name]]).setFontWeight('bold');
  });
}

function createCustomerPaymentFifo(payload, token) {
  requireAdmin_(token); payload = payload || {};
  const lock = LockService.getUserLock(); lock.waitLock(30000);
  try {
    ensureCustomerPaymentSheets_();
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const cid = String(payload.customerId || '').trim();
    const amount = Number(payload.amount);
    if (!cid) throw new Error('Pilih pelanggan terlebih dahulu.');
    if (!Number.isFinite(amount) || amount <= 0) throw new Error('Nominal pembayaran harus lebih dari Rp0.');
    const date = webParseDate_(payload.paymentDate, 'Tanggal pembayaran', true);
    const custSh = ss.getSheetByName('Pelanggan');
    const cr = webRowById_(custSh, cid, 1000);
    if (cr < 0) throw new Error('Pelanggan tidak ditemukan.');
    const customerName = String(custSh.getRange(cr,2).getDisplayValue());
    const orderSh=ss.getSheetByName('Orderan'), detailSh=ss.getSheetByName('DetailOrder'), paySh=ss.getSheetByName('Pembayaran');
    const orders=orderSh.getRange(2,1,1999,26).getValues().filter(r=>String(r[0]).trim() && String(r[2]).trim()===cid && r[16]!=='Diarsipkan');
    const orderMap={}; orders.forEach(r=>orderMap[String(r[0])]={date:r[1],project:r[4],name:r[3]});
    const legacy={};
    paySh.getRange(2,1,2999,18).getValues().forEach(r=>{const oid=String(r[1]).trim(); if(orderMap[oid] && r[8]==='Valid' && r[7]==='Pembayaran') legacy[oid]=(legacy[oid]||0)+(Number(r[3])||0);});
    const details=detailSh.getRange(2,1,2999,8).getValues().filter(r=>String(r[0]).trim() && orderMap[String(r[1]).trim()] && r[6]!=='Dibatalkan').map(r=>({id:String(r[0]),oid:String(r[1]),name:String(r[2]),qty:Number(r[3])||1,price:Number(r[4])||0,sub:(Number(r[3])||1)*(Number(r[4])||0),date:orderMap[String(r[1])].date,project:orderMap[String(r[1])].project}));
    orders.forEach(r=>{const oid=String(r[0]);if(!details.some(d=>d.oid===oid) && (Number(r[17])||0)>0) details.push({id:'ORDER:'+oid,oid,name:String(r[4]),qty:1,price:Number(r[17])||0,sub:Number(r[17])||0,date:r[1],project:String(r[4])});});
    details.sort((a,b)=>new Date(a.date)-new Date(b.date) || a.oid.localeCompare(b.oid) || a.id.localeCompare(b.id));
    // Existing order-level payments are applied FIFO within their order before new allocations.
    const oldByOrder={}; details.forEach(d=>{const arr=oldByOrder[d.oid]||(oldByOrder[d.oid]=[]);arr.push(d);});
    Object.keys(oldByOrder).forEach(oid=>{let left=legacy[oid]||0;oldByOrder[oid].forEach(d=>{const paid=Math.min(d.sub,left);d.paid=paid;left-=paid;});});
    const totalDebt=details.reduce((n,d)=>n+d.sub-(d.paid||0),0);
    if(amount>totalDebt) throw new Error('Nominal melebihi total piutang pelanggan '+customerName+' ('+totalDebt+').');
    const txSh=ss.getSheetByName('PembayaranPelanggan'), alSh=ss.getSheetByName('AlokasiPembayaran');
    const txId=nextId_('CPAY','CPAY-',6), txRow=Math.max(2,txSh.getLastRow()+1);
    txSh.getRange(txRow,1,1,8).setValues([[txId,cid,customerName,date,amount,String(payload.method||'Lainnya'),String(payload.note||''),'Valid']]);
    let left=amount, allocations=[], byOrder={};
    details.forEach(d=>{if(left<=0)return;const debt=d.sub-(d.paid||0);if(debt<=0)return;const take=Math.min(debt,left);left-=take;allocations.push([nextId_('ALOC','ALOC-',7),txId,d.id,d.oid,date,take]);byOrder[d.oid]=(byOrder[d.oid]||0)+take;});
    if(allocations.length) alSh.getRange(Math.max(2,alSh.getLastRow()+1),1,allocations.length,6).setValues(allocations);
    // Mirror allocated totals into legacy Pembayaran so existing spreadsheet formulas stay in sync.
    Object.keys(byOrder).forEach(oid=>{const row=webFirstEmptyRow_(paySh,3000), payId=nextId_('PAY','PAY-',6);paySh.getRange(row,1,1,9).setValues([[payId,oid,date,byOrder[oid],String(payload.method||'Lainnya'),'Alokasi '+txId,txId,'Pembayaran','Valid']]);});
    SpreadsheetApp.flush();
    return {ok:true,id:txId,amount,allocated:amount,allocations:allocations.length,message:'Pembayaran '+txId+' berhasil dialokasikan otomatis dari desain tertua (FIFO).',details:allocations.map(a=>({detailId:a[2],orderId:a[3],amount:a[5]}))};
  } finally { lock.releaseLock(); }
}

/** Immutable period invoice. Supports one month or a continuous month range. */
function getOrCreatePeriodInvoice(payload, token) {
  requireAdmin_(token); payload=payload||{}; ensureCustomerPaymentSheets_();
  const cid=String(payload.customerId||'').trim();
  const startPeriod=String(payload.startPeriod||payload.period||'').trim();
  const endPeriod=String(payload.endPeriod||payload.period||startPeriod).trim();
  if(!cid || !/^\d{4}-\d{2}$/.test(startPeriod) || !/^\d{4}-\d{2}$/.test(endPeriod)) throw new Error('Pelanggan dan rentang periode YYYY-MM wajib dipilih.');
  if(startPeriod>endPeriod) throw new Error('Bulan awal tidak boleh melewati bulan akhir.');
  const periodKey=startPeriod===endPeriod?startPeriod:(startPeriod+' s.d. '+endPeriod);
  const ss=SpreadsheetApp.getActiveSpreadsheet(), snap=ss.getSheetByName('InvoicePeriode');
  const existing=snap.getDataRange().getValues().slice(1).filter(r=>String(r[1])===cid && String(r[3])===periodKey);
  if(existing.length) return {snapshotId:String(existing[0][0]),customer:String(existing[0][2]),period:periodKey,startPeriod,endPeriod,rows:existing.map(r=>({detailId:r[5],orderId:r[6],project:r[7],name:r[8],qty:r[9],price:r[10],subtotal:r[11],paid:r[12],debt:r[13],status:r[14]})),frozen:true};

  const startText=startPeriod+'-01';
  const endDate=new Date(Number(endPeriod.slice(0,4)),Number(endPeriod.slice(5,7)),1);
  const endText=Utilities.formatDate(new Date(endDate.getFullYear(),endDate.getMonth()+1,1),'Asia/Jakarta','yyyy-MM-dd');
  const orderSh=ss.getSheetByName('Orderan'), detailSh=ss.getSheetByName('DetailOrder'), paySh=ss.getSheetByName('Pembayaran');
  const orderRows=orderSh.getRange(2,1,1999,26).getValues().filter(r=>String(r[0]).trim() && String(r[2]).trim()===cid && r[16]!=='Diarsipkan');
  const orderMap={};
  orderRows.forEach(r=>{const d=r[1] instanceof Date?Utilities.formatDate(r[1],'Asia/Jakarta','yyyy-MM-dd'):String(r[1]).slice(0,10); if(d<endText) orderMap[String(r[0])]={date:d,project:String(r[4]||'')};});
  const details=detailSh.getRange(2,1,2999,8).getValues();
  const ledger=[];
  details.forEach(r=>{const oid=String(r[1]).trim(); if(!String(r[0]).trim()||!orderMap[oid]||r[6]==='Dibatalkan')return; const qty=Number(r[3])||1,price=Number(r[4])||0; ledger.push({detailId:String(r[0]),orderId:oid,orderDate:orderMap[oid].date,project:orderMap[oid].project,name:String(r[2]||''),qty,price,subtotal:qty*price,paid:0});});
  orderRows.forEach(r=>{const oid=String(r[0]); if(orderMap[oid]&&!ledger.some(x=>x.orderId===oid)&&Number(r[17])>0)ledger.push({detailId:'ORDER:'+oid,orderId:oid,orderDate:orderMap[oid].date,project:String(r[4]||''),name:String(r[4]||''),qty:1,price:Number(r[17]),subtotal:Number(r[17]),paid:0});});
  ledger.sort((a,b)=>a.orderDate.localeCompare(b.orderDate)||a.orderId.localeCompare(b.orderId)||a.detailId.localeCompare(b.detailId));

  // Reconstruct customer-wide FIFO chronologically. Payments are not restricted to the order
  // where they were originally entered: each payment reduces the oldest outstanding design.
  const payments=paySh.getRange(2,1,2999,18).getValues().filter(r=>r[0]&&r[8]==='Valid'&&String(r[7])==='Pembayaran'&&orderMap[String(r[1]).trim()]&&r[2]);
  payments.sort((a,b)=>new Date(a[2]).getTime()-new Date(b[2]).getTime());
  payments.forEach(p=>{const pd=p[2] instanceof Date?Utilities.formatDate(p[2],'Asia/Jakarta','yyyy-MM-dd'):String(p[2]).slice(0,10); if(pd>=endText)return; let left=Number(p[3])||0; for(let i=0;i<ledger.length&&left>0;i++){const due=ledger[i].subtotal-ledger[i].paid;if(due<=0)continue;const take=Math.min(due,left);ledger[i].paid+=take;left-=take;}});

  const rows=ledger.filter(x=>x.orderDate>=startText&&x.orderDate<endText).map(x=>({detailId:x.detailId,orderId:x.orderId,project:x.project,name:x.name,qty:x.qty,price:x.price,subtotal:x.subtotal,paid:x.paid,debt:x.subtotal-x.paid,status:x.subtotal-x.paid<=0?'Lunas':x.paid>0?'Sebagian':'Belum Lunas'}));
  const customerSh=ss.getSheetByName('Pelanggan'), cr=webRowById_(customerSh,cid,1000), customerName=cr>0?String(customerSh.getRange(cr,2).getDisplayValue()):'';
  const snapshotId=nextId_('PINV','PINV-',6), stamp=new Date();
  const write=rows.map(x=>[snapshotId,cid,customerName,periodKey,stamp,x.detailId,x.orderId,x.project,x.name,x.qty,x.price,x.subtotal,x.paid,x.debt,x.status]);
  if(write.length)snap.getRange(Math.max(2,snap.getLastRow()+1),1,write.length,15).setValues(write);
  return {snapshotId,customer:customerName,period:periodKey,startPeriod,endPeriod,rows,frozen:false};
}

function doPost(e) {
  try {
    const raw = e && e.postData && e.postData.contents ? e.postData.contents : '{}';
    const req = JSON.parse(raw);
    const action = String(req.action || '');
    const args = Array.isArray(req.args) ? req.args : [];
    const token = String(req.token || '');
    let result;

    switch (action) {
      case 'getAuthBootstrapState':
        result = getAuthBootstrapState();
        break;
      case 'bootstrapAdminPassword':
        result = bootstrapAdminPassword(args[0]);
        break;
      case 'loginAdmin':
        result = loginAdmin(args[0], args[1]);
        break;
      case 'validateAdminSession':
        result = validateAdminSession(args[0] || token);
        break;
      case 'logoutAdmin':
        result = logoutAdmin(args[0] || token);
        break;
      case 'getWebAppData':
        result = getWebAppData(token);
        break;
      case 'createWebOrderWithDp':
        result = createWebOrderWithDp(args[0], token);
        break;
      case 'updateWebOrder':
        result = updateWebOrder(args[0], token);
        break;
      case 'archiveWebOrder':
        result = archiveWebOrder(args[0], token);
        break;
      case 'voidWebPayment':
        result = voidWebPayment(args[0], token);
        break;
      case 'ensureWebInvoice':
        result = ensureWebInvoice(args[0], token);
        break;
      case 'createWebPaymentAuthenticated':
        result = createWebPaymentAuthenticated(args[0], token);
        break;
      case 'createCustomer':
        result = createMobileCustomer_(args[0], token);
        break;
      case 'createCustomerPaymentFifo':
        result = createCustomerPaymentFifo(args[0], token);
        break;
      case 'getOrCreatePeriodInvoice':
        result = getOrCreatePeriodInvoice(args[0], token);
        break;
      default:
        throw new Error('Aksi API tidak dikenal: ' + action);
    }
    return odJson_({ ok: true, result: result });
  } catch (err) {
    return odJson_({ ok: false, error: err && err.message ? err.message : String(err) });
  }
}

function odJson_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
