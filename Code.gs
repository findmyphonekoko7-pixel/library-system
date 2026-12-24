/** ระบบยืม-คืนหนังสือ : Google Apps Script + Google Sheets */
var LOAN_DAYS = 7;
var SESSION_SECONDS = 21600; // 6 ชั่วโมง
var TABLES = {
  Users: ['user_id', 'username', 'password_hash', 'salt', 'full_name', 'email', 'phone', 'role', 'created_at'],
  Books: ['book_id', 'title', 'author', 'category', 'created_at'],
  Loans: ['loan_id', 'user_id', 'book_id', 'borrow_date', 'due_date', 'return_date']
};

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('ระบบยืม-คืนหนังสือ')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

// ใช้ Google Sheet ของตัวเอง: วาง ID ระหว่างเครื่องหมายคำพูด (ส่วนที่อยู่ระหว่าง /d/ กับ /edit ใน URL)
// ถ้าเว้นว่าง ระบบจะสร้าง Google Sheet ใหม่ให้อัตโนมัติ
var SHEET_ID = '';

/** รันจากหน้า Editor เพื่อเชื่อม Google Sheet สร้างตาราง และเพิ่มข้อมูลตัวอย่าง */
function setup() {
  var props = PropertiesService.getScriptProperties();
  var active = SpreadsheetApp.getActiveSpreadsheet(); // กรณีเปิด Apps Script จากในชีต
  var id = SHEET_ID || (active && active.getId()) || props.getProperty('DB_ID');
  var ss = id ? SpreadsheetApp.openById(id) : SpreadsheetApp.create('ฐานข้อมูลยืมคืนหนังสือ');
  Object.keys(TABLES).forEach(function (name) {
    var sh = ss.getSheetByName(name) || ss.insertSheet(name);
    if (sh.getLastRow() === 0) {
      write_(sh, 1, TABLES[name]);
      sh.setFrozenRows(1);
    } else if (sh.getDataRange().getDisplayValues()[0].join() !== TABLES[name].join()) {
      throw new Error('แผ่นงาน ' + name + ' มีหัวตารางไม่ตรงกับระบบ กรุณาเปลี่ยนชื่อแผ่นงานเดิมก่อน');
    }
  });
  props.setProperty('DB_ID', ss.getId());
  Logger.log('เชื่อมฐานข้อมูลแล้ว: ' + ss.getUrl());
  // มีข้อมูลอยู่แล้วจะไม่เพิ่มข้อมูลตัวอย่างซ้ำ
  if (Object.keys(TABLES).some(function (name) { return rows_(name).length > 0; })) return;

  addUser_('admin', 'Admin@1234', 'ผู้ดูแลระบบ', 'admin@example.com', '0800000000', 'admin');
  addUser_('somchai', 'Member@1234', 'สมชาย ใจดี', 'somchai@example.com', '0811111111', 'member');
  addUser_('suda', 'Member@1234', 'สุดา รักเรียน', 'suda@example.com', '0822222222', 'member');
  addUser_('anan', 'Member@1234', 'อนันต์ พัฒนา', 'anan@example.com', '0833333333', 'member');
  [['การเขียนโปรแกรมเบื้องต้น', 'วิชัย สอนดี', 'คอมพิวเตอร์'],
   ['ระบบฐานข้อมูล', 'มาลี ศรีสุข', 'คอมพิวเตอร์'],
   ['การวิเคราะห์และออกแบบระบบ', 'ปรีชา เก่งงาน', 'คอมพิวเตอร์'],
   ['ประวัติศาสตร์ไทย', 'กมล ใฝ่รู้', 'ประวัติศาสตร์']
  ].forEach(function (b) { insert_('Books', { title: b[0], author: b[1], category: b[2], created_at: today_(0) }); });
  insert_('Loans', { user_id: 2, book_id: 1, borrow_date: today_(-10), due_date: today_(-3), return_date: today_(-5) });
  insert_('Loans', { user_id: 3, book_id: 2, borrow_date: today_(-2), due_date: today_(5), return_date: '' });
  insert_('Loans', { user_id: 4, book_id: 3, borrow_date: today_(-9), due_date: today_(-2), return_date: '' });
}

/* ---------- ฟังก์ชันภายใน (ลงท้ายด้วย _ หน้าเว็บเรียกตรงไม่ได้) ---------- */
function sheet_(name) {
  var id = SHEET_ID || PropertiesService.getScriptProperties().getProperty('DB_ID');
  if (!id) throw new Error('ยังไม่ได้สร้างฐานข้อมูล กรุณารันฟังก์ชัน setup ก่อน');
  return SpreadsheetApp.openById(id).getSheetByName(name);
}
// เก็บทุกค่าเป็นข้อความ: เบอร์โทรไม่เสียเลข 0 และข้อความที่ขึ้นต้นด้วย = ไม่กลายเป็นสูตร
function write_(sh, row, values) {
  sh.getRange(row, 1, 1, values.length).setNumberFormat('@').setValues([values.map(String)]);
}
function rows_(name) {
  var data = sheet_(name).getDataRange().getDisplayValues();
  var head = data.shift();
  return data.map(function (r, i) {
    var o = { _row: i + 2 };
    head.forEach(function (h, c) { o[h] = r[c]; });
    return o;
  }).filter(function (o) { return o[head[0]] !== ''; }); // ข้ามแถวที่ไม่มีรหัส (แถวว่าง)
}
function insert_(name, obj) {
  var cols = TABLES[name], key = cols[0];
  obj[key] = rows_(name).reduce(function (m, r) { return Math.max(m, Number(r[key])); }, 0) + 1;
  var sh = sheet_(name);
  write_(sh, sh.getLastRow() + 1, cols.map(function (c) { return obj[c] === undefined ? '' : obj[c]; }));
  return obj[key];
}
function today_(offset) {
  var d = new Date(Date.now() + offset * 86400000);
  return Utilities.formatDate(d, 'Asia/Bangkok', 'yyyy-MM-dd');
}
function hash_(password, salt) {
  var bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + password, Utilities.Charset.UTF_8);
  return Utilities.base64Encode(bytes);
}
function addUser_(username, password, fullName, email, phone, role) {
  var salt = Utilities.getUuid();
  return insert_('Users', { username: username, password_hash: hash_(password, salt), salt: salt,
    full_name: fullName, email: email, phone: phone, role: role, created_at: today_(0) });
}
function auth_(token, role) {
  var id = token && CacheService.getScriptCache().get('s_' + token);
  var user = id && rows_('Users').filter(function (u) { return u.user_id === id; })[0];
  if (!user) throw new Error('กรุณาเข้าสู่ระบบใหม่');
  if (role && user.role !== role) throw new Error('คุณไม่มีสิทธิ์ใช้งานส่วนนี้');
  return user;
}
function locked_(fn) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try { var result = fn(); SpreadsheetApp.flush(); return result; }
  finally { lock.releaseLock(); }
}
function text_(value, label, max, required) {
  var s = String(value == null ? '' : value).trim();
  if (required && !s) throw new Error('กรุณากรอก' + label);
  if (s.length > max) throw new Error(label + 'ยาวได้ไม่เกิน ' + max + ' ตัวอักษร');
  return s;
}

/* ---------- ฟังก์ชันที่หน้าเว็บเรียกใช้ ---------- */
function register(f) {
  var username = text_(f.username, 'ชื่อผู้ใช้', 30, true).toLowerCase();
  var password = String(f.password || '');
  var fullName = text_(f.full_name, 'ชื่อ-นามสกุล', 100, true);
  var email = text_(f.email, 'อีเมล', 100, true).toLowerCase();
  var phone = text_(f.phone, 'เบอร์โทร', 10, false);
  if (!/^[a-z0-9_]{4,30}$/.test(username)) throw new Error('ชื่อผู้ใช้ต้องเป็น a-z, 0-9 หรือ _ จำนวน 4-30 ตัว');
  if (password.length < 8 || password.length > 64) throw new Error('รหัสผ่านต้องยาว 8-64 ตัว');
  if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) throw new Error('รูปแบบอีเมลไม่ถูกต้อง');
  if (phone && !/^0\d{8,9}$/.test(phone)) throw new Error('เบอร์โทรต้องเป็นตัวเลข 9-10 หลัก ขึ้นต้นด้วย 0');
  return locked_(function () {
    var dup = rows_('Users').some(function (u) { return u.username === username || u.email === email; });
    if (dup) throw new Error('ชื่อผู้ใช้หรืออีเมลนี้ถูกใช้แล้ว');
    addUser_(username, password, fullName, email, phone, 'member');
    return 'สมัครสมาชิกสำเร็จ กรุณาเข้าสู่ระบบ';
  });
}

function login(username, password, role) {
  var name = String(username || '').trim().toLowerCase();
  var user = rows_('Users').filter(function (u) { return u.username === name && u.role === role; })[0];
  if (!user || user.password_hash !== hash_(String(password || ''), user.salt)) {
    throw new Error('ชื่อผู้ใช้หรือรหัสผ่านไม่ถูกต้อง');
  }
  var token = Utilities.getUuid();
  CacheService.getScriptCache().put('s_' + token, user.user_id, SESSION_SECONDS);
  return { token: token, name: user.full_name, role: user.role };
}

function logout(token) { CacheService.getScriptCache().remove('s_' + token); }

function getBooks() {
  var out = {};
  rows_('Loans').forEach(function (l) { if (!l.return_date) out[l.book_id] = true; });
  return rows_('Books').map(function (b) {
    return { id: b.book_id, title: b.title, author: b.author, category: b.category, available: !out[b.book_id] };
  });
}

function borrowBook(token, bookId) {
  var user = auth_(token, 'member');
  return locked_(function () {
    var book = getBooks().filter(function (b) { return b.id === String(bookId); })[0];
    if (!book) throw new Error('ไม่พบหนังสือ');
    if (!book.available) throw new Error('หนังสือเล่มนี้ถูกยืมไปแล้ว');
    insert_('Loans', { user_id: user.user_id, book_id: book.id, borrow_date: today_(0), due_date: today_(LOAN_DAYS), return_date: '' });
    return 'ยืมหนังสือสำเร็จ กำหนดคืน ' + today_(LOAN_DAYS);
  });
}

function returnBook(token, loanId) {
  var user = auth_(token, 'member');
  return locked_(function () {
    var loan = rows_('Loans').filter(function (l) { return l.loan_id === String(loanId); })[0];
    if (!loan || loan.user_id !== user.user_id) throw new Error('ไม่พบรายการยืมนี้');
    if (loan.return_date) throw new Error('หนังสือเล่มนี้คืนแล้ว');
    write_(sheet_('Loans'), loan._row, TABLES.Loans.map(function (c) { return c === 'return_date' ? today_(0) : loan[c]; }));
    return 'คืนหนังสือสำเร็จ';
  });
}

function loanView_(loans) {
  var books = {}, users = {};
  rows_('Books').forEach(function (b) { books[b.book_id] = b; });
  rows_('Users').forEach(function (u) { users[u.user_id] = u; });
  return loans.map(function (l) {
    var b = books[l.book_id] || {}, u = users[l.user_id] || {};
    return { id: l.loan_id, title: b.title || '-', borrower: u.full_name || '-', phone: u.phone || '',
      borrow_date: l.borrow_date, due_date: l.due_date, return_date: l.return_date,
      overdue: !l.return_date && l.due_date < today_(0) };
  }).reverse();
}

function getMyLoans(token) {
  var user = auth_(token, 'member');
  return loanView_(rows_('Loans').filter(function (l) { return l.user_id === user.user_id; }));
}

function getMembers(token) {
  auth_(token, 'admin');
  return rows_('Users').filter(function (u) { return u.role === 'member'; }).map(function (u) {
    return { id: u.user_id, username: u.username, name: u.full_name, email: u.email, phone: u.phone, created: u.created_at };
  });
}

function addBook(token, f) {
  auth_(token, 'admin');
  var book = { title: text_(f.title, 'ชื่อหนังสือ', 200, true), author: text_(f.author, 'ชื่อผู้แต่ง', 100, true),
    category: text_(f.category, 'หมวดหมู่', 50, false), created_at: today_(0) };
  return locked_(function () { insert_('Books', book); return 'เพิ่มหนังสือสำเร็จ'; });
}

function getBorrowed(token) {
  auth_(token, 'admin');
  return loanView_(rows_('Loans').filter(function (l) { return !l.return_date; }));
}

/* ---------- แก้ไข/ลบ (ผู้ดูแลระบบ) ---------- */
function updateBook(token, bookId, f) {
  auth_(token, 'admin');
  var v = { title: text_(f.title, 'ชื่อหนังสือ', 200, true), author: text_(f.author, 'ชื่อผู้แต่ง', 100, true), category: text_(f.category, 'หมวดหมู่', 50, false) };
  return locked_(function () {
    var b = rows_('Books').filter(function (r) { return r.book_id === String(bookId); })[0];
    if (!b) throw new Error('ไม่พบหนังสือ');
    write_(sheet_('Books'), b._row, TABLES.Books.map(function (c) { return v[c] !== undefined ? v[c] : b[c]; }));
    return 'แก้ไขหนังสือสำเร็จ';
  });
}

function deleteBook(token, bookId) {
  auth_(token, 'admin');
  return locked_(function () {
    var id = String(bookId);
    var b = rows_('Books').filter(function (r) { return r.book_id === id; })[0];
    if (!b) throw new Error('ไม่พบหนังสือ');
    var loans = rows_('Loans').filter(function (l) { return l.book_id === id; });
    if (loans.some(function (l) { return !l.return_date; })) throw new Error('หนังสือเล่มนี้กำลังถูกยืม ลบไม่ได้ กรุณารอให้คืนก่อน');
    // ลบประวัติการยืมของเล่มนี้ก่อน (จากแถวล่างขึ้นบน เพื่อไม่ให้เลขแถวเลื่อน)
    loans.sort(function (a, c) { return c._row - a._row; }).forEach(function (l) { sheet_('Loans').deleteRow(l._row); });
    sheet_('Books').deleteRow(b._row);
    return 'ลบหนังสือสำเร็จ';
  });
}

function updateLoanDue(token, loanId, dueDate) {
  auth_(token, 'admin');
  var d = String(dueDate || '');
  var valid = /^\d{4}-\d{2}-\d{2}$/.test(d) && new Date(d + 'T00:00:00Z').toISOString().slice(0, 10) === d;
  if (!valid) throw new Error('รูปแบบวันที่ไม่ถูกต้อง');
  return locked_(function () {
    var l = rows_('Loans').filter(function (r) { return r.loan_id === String(loanId); })[0];
    if (!l) throw new Error('ไม่พบรายการยืมนี้');
    if (l.return_date) throw new Error('รายการนี้คืนแล้ว แก้ไขกำหนดคืนไม่ได้');
    if (d < l.borrow_date) throw new Error('กำหนดคืนต้องไม่ก่อนวันที่ยืม (' + l.borrow_date + ')');
    write_(sheet_('Loans'), l._row, TABLES.Loans.map(function (c) { return c === 'due_date' ? d : l[c]; }));
    return 'แก้ไขกำหนดคืนสำเร็จ';
  });
}

function deleteLoan(token, loanId) {
  auth_(token, 'admin');
  return locked_(function () {
    var l = rows_('Loans').filter(function (r) { return r.loan_id === String(loanId); })[0];
    if (!l) throw new Error('ไม่พบรายการยืมนี้');
    sheet_('Loans').deleteRow(l._row);
    return 'ลบรายการยืมสำเร็จ หนังสือเล่มนี้กลับเป็นสถานะว่าง';
  });
}
