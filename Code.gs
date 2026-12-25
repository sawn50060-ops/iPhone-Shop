const PR = PropertiesService.getScriptProperties();
const TZ = 'Asia/Bangkok';
const SETTING_KEYS = ['shopName', 'line', 'map', 'bank', 'acc', 'owner', 'qr'];
const STATUSES = ['รอตรวจสลิป', 'ชำระแล้ว', 'จัดส่งแล้ว', 'ยกเลิก'];

function doGet(e) {
  const admin = !!(e && e.parameter && e.parameter.p === 'admin');
  return HtmlService.createHtmlOutputFromFile(admin ? 'Admin' : 'Index')
    .setTitle(admin ? 'หลังร้าน AURORA' : 'AURORA Phone Select')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

// รันฟังก์ชันนี้ครั้งเดียวจากตัวแก้ไข Apps Script แล้วดูรหัสหลังร้านใน Execution log
function setup() {
  if (PR.getProperty('SS')) {
    Logger.log('ตั้งค่าไว้แล้ว รหัสเดิม: ' + PR.getProperty('KEY'));
    return;
  }
  const ss = SpreadsheetApp.create('AURORA หลังร้าน');
  const orders = ss.getSheets()[0].setName('Orders');
  orders.appendRow(['เลขออเดอร์', 'เวลา', 'รุ่นสินค้า', 'ราคา', 'ชื่อ', 'บ้านเลขที่', 'หมู่', 'ตำบล', 'อำเภอ', 'จังหวัด', 'รหัสไปรษณีย์', 'โทร', 'ลิงก์สลิป', 'สถานะ', 'เลขพัสดุ']);
  const prod = ss.insertSheet('Products');
  prod.appendRow(['id', 'ชื่อรุ่น', 'ความจุ/สี', 'ราคา', 'รูปภาพ (JSON)', 'เปิดขาย', 'ลำดับ']);
  [['iPhone 15', '128GB, Pink', 24900], ['iPhone 15 Pro', '256GB, Titanium', 34900], ['iPhone 16', '128GB, Blue', 29900], ['iPhone 16 Pro', '256GB, Desert Titanium', 39900]]
    .forEach((p, i) => prod.appendRow([i + 1, p[0], p[1], p[2], '[]', true, i + 1]));
  const rev = ss.insertSheet('Reviews');
  rev.appendRow(['id', 'productId', 'ชื่อผู้รีวิว', 'ดาว', 'ข้อความ', 'วันที่', 'แสดง']);
  const set = ss.insertSheet('Settings');
  set.appendRow(['key', 'value']);
  SETTING_KEYS.forEach(k => set.appendRow([k, '']));
  const root = DriveApp.createFolder('AURORA หลังร้าน');
  const pics = root.createFolder('รูปสินค้า');
  const slips = root.createFolder('สลิปลูกค้า (ส่วนตัว)');
  const key = Utilities.getUuid().replace(/-/g, '').slice(0, 20);
  PR.setProperties({ SS: ss.getId(), PICS: pics.getId(), SLIPS: slips.getId(), KEY: key });
  Logger.log('รหัสหลังร้าน: ' + key);
}

const ss_ = () => SpreadsheetApp.openById(PR.getProperty('SS'));
const sh_ = name => ss_().getSheetByName(name);
const dataRows_ = name => sh_(name).getDataRange().getValues();

function auth_(k) {
  if (!k || k !== PR.getProperty('KEY')) throw new Error('รหัสหลังร้านไม่ถูกต้อง');
}
function safe_(v, max) {
  const s = String(v == null ? '' : v).trim().slice(0, max || 300);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}
function day_(d) { return d instanceof Date ? Utilities.formatDate(d, TZ, 'dd/MM/yyyy') : String(d || ''); }
function time_(d) { return d instanceof Date ? Utilities.formatDate(d, TZ, 'dd/MM/yyyy HH:mm') : String(d || ''); }
function list_(v) {
  try {
    const a = JSON.parse(v || '[]');
    return Array.isArray(a) ? a.filter(u => /^https:\/\/drive\.google\.com\//.test(u)) : [];
  } catch (e) { return []; }
}

function products_() {
  return dataRows_('Products').slice(1).map((r, i) => ({
    row: i + 2, id: Number(r[0]), name: String(r[1]), info: String(r[2]), price: Number(r[3]) || 0,
    images: list_(r[4]), on: r[5] === true, order: Number(r[6]) || 0
  })).filter(p => p.id).sort((a, b) => a.order - b.order || a.id - b.id);
}
function reviews_() {
  return dataRows_('Reviews').slice(1).map(r => ({
    id: Number(r[0]), productId: Number(r[1]), name: String(r[2]), stars: Number(r[3]) || 5,
    text: String(r[4]), date: day_(r[5]), show: r[6] === true
  })).filter(r => r.id).sort((a, b) => b.id - a.id);
}
function settings_() {
  const o = {};
  dataRows_('Settings').slice(1).forEach(r => o[String(r[0])] = String(r[1] || ''));
  return o;
}
function orders_() {
  return dataRows_('Orders').slice(1).map((r, i) => ({
    row: i + 2, no: String(r[0]), time: time_(r[1]), item: String(r[2]), price: Number(r[3]) || 0,
    name: String(r[4]), phone: String(r[11] || ''), slip: String(r[12] || ''),
    status: String(r[13] || ''), track: String(r[14] || ''),
    addr: [r[5] ? 'บ้านเลขที่ ' + r[5] : '', r[6] ? 'หมู่ ' + r[6] : '', r[7] ? 'ต.' + r[7] : '',
      r[8] ? 'อ.' + r[8] : '', r[9] ? 'จ.' + r[9] : '', r[10] ? String(r[10]) : ''].filter(Boolean).join(' ')
  })).filter(o => o.no).reverse();
}

// ----- หน้าร้าน (ลูกค้าเห็น) -----
function getShop() {
  const st = settings_();
  return {
    products: products_().filter(p => p.on),
    reviews: reviews_().filter(r => r.show),
    pay: { bank: st.bank, acc: st.acc, owner: st.owner, qr: st.qr },
    shop: { name: st.shopName, line: st.line, map: st.map }
  };
}

function placeOrder(d) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const p = products_().find(x => x.id === Number(d.id) && x.on);
    if (!p) throw new Error('รุ่นนี้ปิดขายแล้ว กรุณาเลือกรุ่นอื่น');
    if (['a', 'b', 'h', 't', 'am', 'pv', 'z'].some(k => !String(d[k] || '').trim())) throw new Error('กรุณากรอกข้อมูลจัดส่งให้ครบ');
    if (!/^[0-9]{5}$/.test(String(d.z).trim())) throw new Error('รหัสไปรษณีย์ต้องเป็นตัวเลข 5 หลัก');
    const phone = String(d.b).replace(/[\s-]/g, '');
    if (!/^[0-9]{9,10}$/.test(phone)) throw new Error('เบอร์โทรไม่ถูกต้อง');
    if (!/^data:image\/jpeg;base64,/.test(d.slip || '') || d.slip.length > 4000000) throw new Error('รูปสลิปไม่ถูกต้อง กรุณาเลือกใหม่');

    const no = 'A' + Date.now().toString(36).toUpperCase();
    const file = DriveApp.getFolderById(PR.getProperty('SLIPS')).createFile(
      Utilities.newBlob(Utilities.base64Decode(d.slip.split(',')[1]), 'image/jpeg', no + '.jpg'));
    const s = sh_('Orders');
    const row = s.getLastRow() + 1;
    s.getRange(row, 11, 1, 2).setNumberFormat('@');
    s.getRange(row, 1, 1, 15).setValues([[no, new Date(), safe_(p.name + ' ' + p.info), p.price,
      safe_(d.a), safe_(d.h), safe_(d.mo), safe_(d.t), safe_(d.am), safe_(d.pv),
      String(d.z).trim(), phone, file.getUrl(), 'รอตรวจสลิป', '']]);
    notify_(no, p, d, phone);
    return no;
  } finally {
    lock.releaseLock();
  }
}

function notify_(no, p, d, phone) {
  try {
    MailApp.sendEmail(Session.getEffectiveUser().getEmail(), 'ออเดอร์ใหม่ ' + no,
      'รุ่น: ' + p.name + ' ' + p.info + '\nราคา: ' + p.price + ' บาท\nชื่อ: ' + d.a + '\nโทร: ' + phone +
      '\nตรวจสลิปที่หน้าหลังร้าน');
  } catch (e) {
    Logger.log('แจ้งอีเมลไม่สำเร็จ: ' + e);
  }
}

// ----- หลังร้าน (เจ้าของร้านเท่านั้น) -----
function adminData(k) {
  auth_(k);
  return { orders: orders_(), products: products_(), reviews: reviews_(), settings: settings_() };
}

function setOrder(k, row, status, track) {
  auth_(k);
  if (!STATUSES.includes(status)) throw new Error('สถานะไม่ถูกต้อง');
  const s = sh_('Orders');
  if (row < 2 || row > s.getLastRow()) throw new Error('ไม่พบออเดอร์นี้');
  s.getRange(row, 14, 1, 2).setValues([[status, safe_(track, 60)]]);
}

function saveProduct(k, p) {
  auth_(k);
  const s = sh_('Products'), v = dataRows_('Products');
  let row = -1, next = 1;
  for (let i = 1; i < v.length; i++) {
    const id = Number(v[i][0]);
    next = Math.max(next, id + 1);
    if (p.id && id === Number(p.id)) row = i + 1;
  }
  if (!String(p.name || '').trim()) throw new Error('กรุณาใส่ชื่อรุ่น');
  const price = Number(p.price);
  if (!(price >= 0)) throw new Error('ราคาไม่ถูกต้อง');
  const id = p.id ? Number(p.id) : next;
  if (row < 0) row = s.getLastRow() + 1;
  const images = (Array.isArray(p.images) ? p.images : [])
    .filter(u => /^https:\/\/drive\.google\.com\//.test(u)).slice(0, 12);
  s.getRange(row, 1, 1, 7).setValues([[id, safe_(p.name, 120), safe_(p.info, 120), price,
    JSON.stringify(images), p.on === true, Number(p.order) || id]]);
  return id;
}

function saveReview(k, r) {
  auth_(k);
  const s = sh_('Reviews'), v = dataRows_('Reviews');
  let row = -1, next = 1;
  for (let i = 1; i < v.length; i++) {
    const id = Number(v[i][0]);
    next = Math.max(next, id + 1);
    if (r.id && id === Number(r.id)) row = i + 1;
  }
  if (!String(r.text || '').trim()) throw new Error('กรุณาใส่ข้อความรีวิว');
  const old = row > 0 ? v[row - 1][5] : null;
  const date = old ? day_(old) : Utilities.formatDate(new Date(), TZ, 'dd/MM/yyyy');
  const id = r.id ? Number(r.id) : next;
  if (row < 0) row = s.getLastRow() + 1;
  s.getRange(row, 6).setNumberFormat('@');
  s.getRange(row, 1, 1, 7).setValues([[id, Number(r.productId), safe_(r.name, 60),
    Math.min(5, Math.max(1, Number(r.stars) || 5)), safe_(r.text, 1000), date, r.show === true]]);
}

function deleteReview(k, id) {
  auth_(k);
  const s = sh_('Reviews'), v = dataRows_('Reviews');
  for (let i = 1; i < v.length; i++) {
    if (Number(v[i][0]) === Number(id)) { s.deleteRow(i + 1); return; }
  }
  throw new Error('ไม่พบรีวิวนี้');
}

function uploadImage(k, dataUrl, kind) {
  auth_(k);
  if (!/^data:image\/jpeg;base64,/.test(dataUrl || '') || dataUrl.length > 4000000) throw new Error('รูปไม่ถูกต้องหรือใหญ่เกินไป');
  const f = DriveApp.getFolderById(PR.getProperty('PICS')).createFile(
    Utilities.newBlob(Utilities.base64Decode(dataUrl.split(',')[1]), 'image/jpeg', (kind || 'img') + '-' + Date.now() + '.jpg'));
  f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return 'https://drive.google.com/thumbnail?id=' + f.getId() + '&sz=w1200';
}

function saveSettings(k, st) {
  auth_(k);
  const s = sh_('Settings'), v = dataRows_('Settings');
  SETTING_KEYS.forEach(key => {
    const i = v.findIndex((r, j) => j > 0 && String(r[0]) === key);
    if (i > 0 && st[key] !== undefined) {
      s.getRange(i + 1, 2).setNumberFormat('@').setValue(String(st[key]).trim().slice(0, 300));
    }
  });
}
// ----- ตัวเชื่อมสำหรับหน้าร้าน (Index.html) เวอร์ชันเก่า -----
function shopData() {
  const s = getShop();
  return {
    products: s.products.map(p => ({
      id: p.id, name: p.name, info: p.info, price: p.price,
      img: p.images[0] || '', images: p.images, on: p.on
    })),
    pay: s.pay,
    reviews: s.reviews,
    shop: s.shop
  };
}

function order(d) {
  return placeOrder({
    id: d.id, a: d.name || d.a, b: d.phone || d.b,
    h: d.house || d.h || '-', mo: d.moo || d.mo || '-',
    t: d.tambon || d.t || '-', am: d.amphoe || d.am || '-',
    pv: d.province || d.pv || '-', z: d.zip || d.z || '10000',
    slip: d.slip
  });
}
