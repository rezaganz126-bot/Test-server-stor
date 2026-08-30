/**
 * HANZGMAIL — Google Apps Script Backend
 * Database: Google Spreadsheet
 *
 * CATATAN KEAMANAN:
 * - Backend ini TIDAK membuat akun Google/Gmail secara otomatis.
 * - Backend ini TIDAK menyimpan password akun Gmail yang disetor.
 * - "generateGmail" hanya mengambil nama/alamat dari stok yang dimasukkan admin.
 * - Verifikasi status "Live/Aktif" harus dilakukan secara sah oleh pemilik akun;
 *   backend tidak melakukan credential checking.
 *
 * SETUP:
 * 1. Buat / buka Google Spreadsheet.
 * 2. Extensions > Apps Script.
 * 3. Ganti isi Code.gs dengan file ini.
 * 4. Jalankan setup() sekali dan izinkan akses.
 * 5. Jalankan createAdmin() sekali.
 * 6. Deploy > New deployment > Web app.
 *    Execute as: Me
 *    Who has access: Anyone
 * 7. Pakai URL /exec dari deployment pada CONFIG.API_URL di index.html.
 *
 * LOGIN ADMIN DEFAULT:
 * username: admin
 * password: HANZGMAIL@2026
 *
 * Ganti password admin setelah login jika backend kamu nantinya diberi fitur
 * perubahan password. Jangan menaruh password admin di index.html.
 */

const APP = {
  SHEETS: {
    USERS: 'Users',
    SESSIONS: 'Sessions',
    STOCK: 'Stock',
    SUBMISSIONS: 'Submissions',
    WITHDRAWALS: 'Withdrawals',
    SETTINGS: 'Settings',
    LOGS: 'Logs'
  },
  PRICE_PER_GMAIL: 4300,
  ADMIN_BALANCE: 10000000,
  SESSION_DAYS: 30,
  MAX_GENERATE: 100,
  MAX_SUBMIT_PER_REQUEST: 100,
  WITHDRAW_AMOUNTS: [5000, 10000, 25000, 50000, 100000, 250000, 500000, 750000, 1000000],
  ADMIN_USERNAME: 'admin',
  ADMIN_PASSWORD: 'HANZGMAIL@2026'
};

function doGet() {
  return json_({
    ok: true,
    app: 'HANZGMAIL',
    version: '1.0',
    message: 'HANZGMAIL API aktif. Gunakan POST untuk operasi aplikasi.'
  });
}

function doPost(e) {
  try {
    setup();
    const body = parseBody_(e);
    const action = String(body.action || '').trim();

    if (!action) return json_({ok:false, message:'Action tidak ditemukan.'});

    switch (action) {
      case 'login': return handleLogin_(body);
      case 'register': return handleRegister_(body);
      case 'googleLogin':
        return json_({
          ok:false,
          message:'Login Google belum diaktifkan pada backend ini. Gunakan OAuth/Identity Services yang sah jika ingin mengaktifkannya.'
        });
      case 'dashboard': return handleDashboard_(body);
      case 'generateGmail': return handleGenerate_(body);
      case 'submitStor': return handleSubmit_(body);
      case 'history': return handleHistory_(body);
      case 'withdraw': return handleWithdraw_(body);
      case 'adminData': return handleAdminData_(body);
      case 'saveStock': return handleSaveStock_(body);
      case 'adminReviewSubmission': return handleReviewSubmission_(body);
      case 'adminReviewWithdrawal': return handleReviewWithdrawal_(body);
      default:
        return json_({ok:false, message:'Action tidak dikenal: ' + action});
    }
  } catch (err) {
    log_('ERROR', err && err.stack ? err.stack : String(err));
    return json_({ok:false, message:safeError_(err)});
  }
}

/* =========================
   SETUP / DATABASE
   ========================= */

function setup() {
  const ss = getDb_();

  const schemas = {};
  schemas[APP.SHEETS.USERS] = [
    'uid','name','email','username','passwordHash','role','balance','createdAt','updatedAt','active'
  ];
  schemas[APP.SHEETS.SESSIONS] = [
    'token','uid','createdAt','expiresAt','active'
  ];
  schemas[APP.SHEETS.STOCK] = [
    'id','value','createdAt','used','usedAt'
  ];
  schemas[APP.SHEETS.SUBMISSIONS] = [
    'id','uid','email','status','amount','createdAt','reviewedAt','reviewNote'
  ];
  schemas[APP.SHEETS.WITHDRAWALS] = [
    'id','uid','amount','method','account','status','createdAt','reviewedAt','reviewNote'
  ];
  schemas[APP.SHEETS.SETTINGS] = ['key','value'];
  schemas[APP.SHEETS.LOGS] = ['time','level','message'];

  Object.keys(schemas).forEach(function(name) {
    ensureSheet_(ss, name, schemas[name]);
  });

  setSettingIfMissing_('PRICE_PER_GMAIL', APP.PRICE_PER_GMAIL);
  setSettingIfMissing_('ADMIN_BALANCE', APP.ADMIN_BALANCE);
  setSettingIfMissing_('SETUP_VERSION', '1.0');
  return true;
}

function createAdmin() {
  setup();

  const users = readObjects_(APP.SHEETS.USERS);
  const exists = users.find(function(u) {
    return String(u.username).toLowerCase() === APP.ADMIN_USERNAME.toLowerCase();
  });

  if (exists) {
    return {
      ok: true,
      created: false,
      message: 'Admin sudah ada.',
      username: APP.ADMIN_USERNAME
    };
  }

  const now = now_();
  appendObject_(APP.SHEETS.USERS, {
    uid: 'admin-' + Utilities.getUuid(),
    name: 'Administrator',
    email: 'admin@hanzgmail.local',
    username: APP.ADMIN_USERNAME,
    passwordHash: hashPassword_(APP.ADMIN_PASSWORD),
    role: 'admin',
    balance: APP.ADMIN_BALANCE,
    createdAt: now,
    updatedAt: now,
    active: true
  });

  setSetting_('ADMIN_BALANCE', APP.ADMIN_BALANCE);
  return {
    ok: true,
    created: true,
    username: APP.ADMIN_USERNAME,
    message: 'Admin berhasil dibuat.'
  };
}

/**
 * Opsional: jalankan setelah setup untuk memastikan admin ada.
 * Bisa dipilih sebagai fungsi Run di Apps Script.
 */
function setupAndCreateAdmin() {
  setup();
  return createAdmin();
}

function getDb_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('SPREADSHEET_ID');

  if (id) {
    try {
      return SpreadsheetApp.openById(id);
    } catch (e) {
      throw new Error('SPREADSHEET_ID tidak valid.');
    }
  }

  const active = SpreadsheetApp.getActiveSpreadsheet();
  if (!active) {
    throw new Error(
      'Spreadsheet belum terhubung. Buka Apps Script dari Google Spreadsheet yang akan menjadi database, lalu jalankan setup().'
    );
  }
  return active;
}

function ensureSheet_(ss, name, headers) {
  let sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);

  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, headers.length).setValues([headers]);
    sh.setFrozenRows(1);
  } else {
    const current = sh.getRange(1, 1, 1, Math.max(sh.getLastColumn(), headers.length)).getValues()[0];
    const missing = headers.some(function(h, i) { return String(current[i] || '') !== h; });
    if (missing) {
      sh.clear();
      sh.getRange(1, 1, 1, headers.length).setValues([headers]);
      sh.setFrozenRows(1);
    }
  }
}

function readObjects_(sheetName) {
  const sh = getDb_().getSheetByName(sheetName);
  if (!sh || sh.getLastRow() < 2) return [];

  const values = sh.getDataRange().getValues();
  const headers = values.shift().map(String);

  return values.map(function(row) {
    const obj = {};
    headers.forEach(function(h, i) {
      obj[h] = row[i];
    });
    return obj;
  });
}

function appendObject_(sheetName, obj) {
  const sh = getDb_().getSheetByName(sheetName);
  const headers = sh.getRange(1,1,1,sh.getLastColumn()).getValues()[0];
  const row = headers.map(function(h) {
    return obj[h] !== undefined ? obj[h] : '';
  });
  sh.appendRow(row);
}

function updateObjects_(sheetName, predicate, patch) {
  const sh = getDb_().getSheetByName(sheetName);
  if (!sh || sh.getLastRow() < 2) return 0;

  const range = sh.getDataRange();
  const values = range.getValues();
  const headers = values[0].map(String);
  let count = 0;

  for (let r = 1; r < values.length; r++) {
    const obj = {};
    headers.forEach(function(h, i) { obj[h] = values[r][i]; });

    if (predicate(obj)) {
      Object.keys(patch).forEach(function(k) {
        const idx = headers.indexOf(k);
        if (idx >= 0) values[r][idx] = patch[k];
      });
      count++;
    }
  }

  if (count) range.setValues(values);
  return count;
}

/* =========================
   AUTH
   ========================= */

function handleLogin_(body) {
  const username = String(body.username || '').trim().toLowerCase();
  const password = String(body.password || '');

  if (!username || !password) {
    return json_({ok:false, message:'Username dan password wajib diisi.'});
  }

  const users = readObjects_(APP.SHEETS.USERS);
  const user = users.find(function(u) {
    return String(u.username || '').toLowerCase() === username ||
           String(u.email || '').toLowerCase() === username;
  });

  if (!user || String(user.active).toLowerCase() === 'false') {
    return json_({ok:false, message:'Akun tidak ditemukan atau dinonaktifkan.'});
  }

  if (String(user.passwordHash) !== hashPassword_(password)) {
    return json_({ok:false, message:'Username/email atau password salah.'});
  }

  const token = createSession_(String(user.uid));
  const safeUser = publicUser_(user);

  return json_({
    ok:true,
    message:'Login berhasil.',
    token:token,
    user:safeUser
  });
}

function handleRegister_(body) {
  const name = String(body.name || '').trim();
  const email = String(body.email || '').trim().toLowerCase();
  const username = String(body.username || '').trim().toLowerCase();
  const password = String(body.password || '');

  if (!name || !email || !username || !password) {
    return json_({ok:false, message:'Semua field wajib diisi.'});
  }
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) {
    return json_({ok:false, message:'Format email tidak valid.'});
  }
  if (!/^[a-z0-9._-]{3,30}$/.test(username)) {
    return json_({ok:false, message:'Username 3-30 karakter: huruf kecil, angka, titik, garis bawah, atau strip.'});
  }
  if (password.length < 6) {
    return json_({ok:false, message:'Password minimal 6 karakter.'});
  }

  const users = readObjects_(APP.SHEETS.USERS);
  const duplicate = users.some(function(u) {
    return String(u.email || '').toLowerCase() === email ||
           String(u.username || '').toLowerCase() === username;
  });

  if (duplicate) {
    return json_({ok:false, message:'Email atau username sudah digunakan.'});
  }

  const uid = Utilities.getUuid();
  const now = now_();

  appendObject_(APP.SHEETS.USERS, {
    uid: uid,
    name: name,
    email: email,
    username: username,
    passwordHash: hashPassword_(password),
    role: 'user',
    balance: 0,
    createdAt: now,
    updatedAt: now,
    active: true
  });

  log_('INFO', 'User registered: ' + uid);

  return json_({
    ok:true,
    message:'Akun berhasil dibuat. Silakan login.',
    user:{
      uid:uid,
      name:name,
      email:email,
      username:username,
      role:'user',
      balance:0
    }
  });
}

function createSession_(uid) {
  const token = Utilities.getUuid() + '-' + Utilities.getUuid().replace(/-/g,'');
  const now = new Date();
  const expires = new Date(now.getTime() + APP.SESSION_DAYS * 86400000);

  appendObject_(APP.SHEETS.SESSIONS, {
    token:token,
    uid:uid,
    createdAt:now,
    expiresAt:expires,
    active:true
  });

  return token;
}

function requireUser_(body) {
  const token = String(body.token || '').trim();
  if (!token) throw new Error('Sesi login tidak ditemukan. Silakan login kembali.');

  const sessions = readObjects_(APP.SHEETS.SESSIONS);
  const session = sessions.find(function(s) {
    return String(s.token) === token && String(s.active).toLowerCase() !== 'false';
  });

  if (!session) throw new Error('Sesi tidak valid. Silakan login kembali.');

  const expires = new Date(session.expiresAt);
  if (isNaN(expires.getTime()) || expires.getTime() < Date.now()) {
    updateObjects_(APP.SHEETS.SESSIONS, function(x) {
      return String(x.token) === token;
    }, {active:false});
    throw new Error('Sesi sudah kedaluwarsa. Silakan login kembali.');
  }

  const users = readObjects_(APP.SHEETS.USERS);
  const user = users.find(function(u) {
    return String(u.uid) === String(session.uid);
  });

  if (!user || String(user.active).toLowerCase() === 'false') {
    throw new Error('Akun tidak tersedia atau dinonaktifkan.');
  }

  return user;
}

function requireAdmin_(body) {
  const user = requireUser_(body);
  if (String(user.role).toLowerCase() !== 'admin') {
    throw new Error('Akses admin diperlukan.');
  }
  return user;
}

function publicUser_(u) {
  return {
    uid: String(u.uid || ''),
    name: String(u.name || ''),
    email: String(u.email || ''),
    username: String(u.username || ''),
    role: String(u.role || 'user'),
    balance: Number(u.balance) || 0
  };
}

/* =========================
   DASHBOARD
   ========================= */

function handleDashboard_(body) {
  const user = requireUser_(body);
  const stats = userStats_(String(user.uid));

  return json_({
    ok:true,
    user:publicUser_(user),
    stats:stats,
    price:Number(getSetting_('PRICE_PER_GMAIL', APP.PRICE_PER_GMAIL)) || APP.PRICE_PER_GMAIL
  });
}

function userStats_(uid) {
  const rows = readObjects_(APP.SHEETS.SUBMISSIONS).filter(function(x) {
    return String(x.uid) === uid;
  });

  return {
    accepted: rows.filter(function(x){return String(x.status)==='Diterima';}).length,
    pending: rows.filter(function(x){return String(x.status)==='Pending';}).length,
    rejected: rows.filter(function(x){return String(x.status)==='Ditolak';}).length
  };
}

/* =========================
   STOCK / GENERATE
   ========================= */

function handleGenerate_(body) {
  const user = requireUser_(body);
  const amount = Number(body.amount);

  if (!isFinite(amount) || amount < 1) {
    return json_({ok:false, message:'Jumlah generate minimal 1.'});
  }

  const qty = Math.min(APP.MAX_GENERATE, Math.floor(amount));
  const rows = readObjects_(APP.SHEETS.STOCK).filter(function(x) {
    return String(x.used).toLowerCase() !== 'true' && String(x.value || '').trim();
  });

  const selected = rows.slice(0, qty);
  if (!selected.length) {
    return json_({ok:true, items:[], message:'Stok nama/alamat kosong. Minta admin menambahkan stok.'});
  }

  // Tandai stok sudah diambil untuk mencegah dua user menerima item yang sama.
  const ids = selected.map(function(x){return String(x.id);});
  updateObjects_(APP.SHEETS.STOCK, function(x) {
    return ids.indexOf(String(x.id)) >= 0;
  }, {
    used:true,
    usedAt:now_()
  });

  const items = selected.map(function(x){return String(x.value).trim();});

  log_('INFO', 'Stock generated by uid=' + user.uid + ' qty=' + items.length);

  return json_({
    ok:true,
    items:items,
    message:items.length + ' item berhasil diambil dari stok.'
  });
}

function handleSaveStock_(body) {
  requireAdmin_(body);

  const stock = Array.isArray(body.stock) ? body.stock : [];
  if (!stock.length) return json_({ok:false, message:'Stok kosong.'});

  const cleaned = stock.map(function(x) {
    return String(x || '').trim().toLowerCase();
  }).filter(Boolean);

  const unique = [];
  const seen = {};
  cleaned.forEach(function(x) {
    if (!seen[x]) {
      seen[x] = true;
      unique.push(x);
    }
  });

  const existing = readObjects_(APP.SHEETS.STOCK)
    .filter(function(x){return String(x.used).toLowerCase() !== 'true';})
    .map(function(x){return String(x.value).trim().toLowerCase();});

  const existingMap = {};
  existing.forEach(function(x){existingMap[x]=true;});

  const now = now_();
  let added = 0;

  unique.forEach(function(value) {
    if (existingMap[value]) return;
    appendObject_(APP.SHEETS.STOCK, {
      id:Utilities.getUuid(),
      value:value,
      createdAt:now,
      used:false,
      usedAt:''
    });
    added++;
  });

  return json_({
    ok:true,
    added:added,
    message:added + ' stok berhasil disimpan.'
  });
}

/* =========================
   SUBMISSION
   ========================= */

function handleSubmit_(body) {
  const user = requireUser_(body);
  const gmails = Array.isArray(body.gmails) ? body.gmails : [];

  if (!gmails.length) return json_({ok:false, message:'Tidak ada alamat yang dikirim.'});
  if (gmails.length > APP.MAX_SUBMIT_PER_REQUEST) {
    return json_({ok:false, message:'Maksimal ' + APP.MAX_SUBMIT_PER_REQUEST + ' alamat per pengajuan.'});
  }

  const normalized = [];
  const seen = {};

  gmails.forEach(function(x) {
    const email = String(x || '').trim().toLowerCase();
    if (!email) return;
    if (!/^[^\s@]+@gmail\.com$/i.test(email)) return;
    if (!seen[email]) {
      seen[email] = true;
      normalized.push(email);
    }
  });

  if (!normalized.length) {
    return json_({ok:false, message:'Tidak ditemukan alamat @gmail.com yang valid.'});
  }

  const all = readObjects_(APP.SHEETS.SUBMISSIONS);
  const historical = {};
  all.forEach(function(x){historical[String(x.email).toLowerCase()] = true;});

  const now = now_();
  const price = Number(getSetting_('PRICE_PER_GMAIL', APP.PRICE_PER_GMAIL)) || APP.PRICE_PER_GMAIL;
  let acceptedForQueue = 0;
  const skipped = [];

  normalized.forEach(function(email) {
    if (historical[email]) {
      skipped.push(email);
      return;
    }

    appendObject_(APP.SHEETS.SUBMISSIONS, {
      id:Utilities.getUuid(),
      uid:String(user.uid),
      email:email,
      status:'Pending',
      amount:price,
      createdAt:now,
      reviewedAt:'',
      reviewNote:''
    });

    historical[email] = true;
    acceptedForQueue++;
  });

  return json_({
    ok:true,
    message:acceptedForQueue + ' Gmail masuk antrean review' +
      (skipped.length ? '. ' + skipped.length + ' duplikat dilewati.' : '.')
  });
}

function handleHistory_(body) {
  const user = requireUser_(body);
  const uid = String(user.uid);

  const rows = readObjects_(APP.SHEETS.SUBMISSIONS)
    .filter(function(x){return String(x.uid) === uid;})
    .sort(function(a,b){return new Date(b.createdAt)-new Date(a.createdAt);});

  return json_({
    ok:true,
    items:rows.slice(0,200).map(function(x){
      return {
        id:String(x.id),
        email:String(x.email),
        status:String(x.status || 'Pending'),
        amount:Number(x.amount)||0,
        createdAt:formatDate_(x.createdAt)
      };
    })
  });
}

/* =========================
   WITHDRAWAL
   ========================= */

function handleWithdraw_(body) {
  const user = requireUser_(body);
  const amount = Number(body.amount);
  const method = String(body.method || '').trim();
  const account = String(body.account || '').trim();

  if (APP.WITHDRAW_AMOUNTS.indexOf(amount) < 0) {
    return json_({ok:false, message:'Nominal penarikan tidak tersedia.'});
  }

  if (['BCA','BSI','DANA','GoPay','OVO'].indexOf(method) < 0) {
    return json_({ok:false, message:'Metode penarikan tidak tersedia.'});
  }

  if (!account || account.length < 4 || account.length > 40) {
    return json_({ok:false, message:'Nomor rekening/wallet tidak valid.'});
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);

  try {
    const users = readObjects_(APP.SHEETS.USERS);
    const freshUser = users.find(function(x){return String(x.uid)===String(user.uid);});
    if (!freshUser) throw new Error('Akun tidak ditemukan.');

    const balance = Number(freshUser.balance) || 0;
    if (balance < amount) {
      return json_({ok:false, message:'Saldo tidak mencukupi.'});
    }

    // Saldo dikunci/dipotong saat pengajuan agar tidak bisa diajukan dua kali.
    updateObjects_(APP.SHEETS.USERS, function(x){
      return String(x.uid)===String(user.uid);
    }, {
      balance:balance-amount,
      updatedAt:now_()
    });

    appendObject_(APP.SHEETS.WITHDRAWALS, {
      id:Utilities.getUuid(),
      uid:String(user.uid),
      amount:amount,
      method:method,
      account:account,
      status:'Pending',
      createdAt:now_(),
      reviewedAt:'',
      reviewNote:''
    });

    return json_({
      ok:true,
      message:'Penarikan diajukan dan menunggu verifikasi admin.'
    });
  } finally {
    lock.releaseLock();
  }
}

/* =========================
   ADMIN
   ========================= */

function handleAdminData_(body) {
  requireAdmin_(body);

  const users = readObjects_(APP.SHEETS.USERS);
  const submissions = readObjects_(APP.SHEETS.SUBMISSIONS);
  const withdrawals = readObjects_(APP.SHEETS.WITHDRAWALS);

  const pendingSubmissions = submissions.filter(function(x){return String(x.status)==='Pending';});
  const pendingWithdrawals = withdrawals.filter(function(x){return String(x.status)==='Pending';});

  const admin = users.find(function(x){return String(x.role).toLowerCase()==='admin';});
  const adminBalance = admin ? Number(admin.balance)||0 : Number(getSetting_('ADMIN_BALANCE',APP.ADMIN_BALANCE))||APP.ADMIN_BALANCE;

  return json_({
    ok:true,
    adminBalance:adminBalance,
    usersCount:users.filter(function(x){return String(x.role).toLowerCase()!=='admin';}).length,
    pendingSubmissions:pendingSubmissions.length,
    pendingWithdrawals:pendingWithdrawals.length,
    submissions:pendingSubmissions.slice(0,200).map(function(x){
      return {
        id:String(x.id),
        email:String(x.email),
        status:String(x.status),
        uid:String(x.uid),
        amount:Number(x.amount)||0,
        createdAt:formatDate_(x.createdAt)
      };
    }),
    withdrawals:pendingWithdrawals.slice(0,200).map(function(x){
      return {
        id:String(x.id),
        amount:Number(x.amount)||0,
        method:String(x.method),
        account:String(x.account),
        status:String(x.status),
        uid:String(x.uid),
        createdAt:formatDate_(x.createdAt)
      };
    })
  });
}

function handleReviewSubmission_(body) {
  const admin = requireAdmin_(body);
  const id = String(body.id || '').trim();
  const status = String(body.status || '').trim();

  if (!id || ['Diterima','Ditolak'].indexOf(status)<0) {
    return json_({ok:false, message:'ID atau status tidak valid.'});
  }

  const rows = readObjects_(APP.SHEETS.SUBMISSIONS);
  const item = rows.find(function(x){return String(x.id)===id;});

  if (!item) return json_({ok:false, message:'Pengajuan tidak ditemukan.'});
  if (String(item.status)!=='Pending') {
    return json_({ok:false, message:'Pengajuan sudah direview.'});
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);

  try {
    updateObjects_(APP.SHEETS.SUBMISSIONS, function(x){
      return String(x.id)===id && String(x.status)==='Pending';
    }, {
      status:status,
      reviewedAt:now_(),
      reviewNote:'Reviewed by ' + admin.username
    });

    if (status === 'Diterima') {
      const amount = Number(item.amount)||0;
      creditUser_(String(item.uid), amount);
      creditAdmin_(amount);
    }

    return json_({
      ok:true,
      message:'Storan ditandai ' + status + '.'
    });
  } finally {
    lock.releaseLock();
  }
}

function handleReviewWithdrawal_(body) {
  const admin = requireAdmin_(body);
  const id = String(body.id || '').trim();
  const status = String(body.status || '').trim();

  if (!id || ['Dibayar','Ditolak'].indexOf(status)<0) {
    return json_({ok:false, message:'ID atau status tidak valid.'});
  }

  const rows = readObjects_(APP.SHEETS.WITHDRAWALS);
  const item = rows.find(function(x){return String(x.id)===id;});

  if (!item) return json_({ok:false, message:'Pengajuan penarikan tidak ditemukan.'});
  if (String(item.status)!=='Pending') {
    return json_({ok:false, message:'Pengajuan sudah direview.'});
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);

  try {
    updateObjects_(APP.SHEETS.WITHDRAWALS, function(x){
      return String(x.id)===id && String(x.status)==='Pending';
    }, {
      status:status,
      reviewedAt:now_(),
      reviewNote:'Reviewed by ' + admin.username
    });

    if (status === 'Ditolak') {
      // Refund saldo user jika withdrawal ditolak.
      creditUser_(String(item.uid), Number(item.amount)||0);
    }

    return json_({
      ok:true,
      message:'Penarikan ditandai ' + status + '.'
    });
  } finally {
    lock.releaseLock();
  }
}

/* =========================
   BALANCE HELPERS
   ========================= */

function creditUser_(uid, amount) {
  const users = readObjects_(APP.SHEETS.USERS);
  const user = users.find(function(x){return String(x.uid)===uid;});
  if (!user) throw new Error('User penerima saldo tidak ditemukan.');

  const current = Number(user.balance)||0;
  updateObjects_(APP.SHEETS.USERS, function(x){
    return String(x.uid)===uid;
  }, {
    balance:current+amount,
    updatedAt:now_()
  });
}

function creditAdmin_(amount) {
  const users = readObjects_(APP.SHEETS.USERS);
  const admin = users.find(function(x){return String(x.role).toLowerCase()==='admin';});
  if (!admin) return;

  const current = Number(admin.balance)||0;
  const next = current + (Number(amount)||0);

  updateObjects_(APP.SHEETS.USERS, function(x){
    return String(x.uid)===String(admin.uid);
  }, {
    balance:next,
    updatedAt:now_()
  });

  setSetting_('ADMIN_BALANCE', next);
}

/* =========================
   SETTINGS
   ========================= */

function getSetting_(key, fallback) {
  const rows = readObjects_(APP.SHEETS.SETTINGS);
  const row = rows.find(function(x){return String(x.key)===String(key);});
  return row ? row.value : fallback;
}

function setSetting_(key, value) {
  const rows = readObjects_(APP.SHEETS.SETTINGS);
  const exists = rows.some(function(x){return String(x.key)===String(key);});

  if (exists) {
    updateObjects_(APP.SHEETS.SETTINGS, function(x){
      return String(x.key)===String(key);
    }, {value:value});
  } else {
    appendObject_(APP.SHEETS.SETTINGS, {key:key, value:value});
  }
}

function setSettingIfMissing_(key, value) {
  const rows = readObjects_(APP.SHEETS.SETTINGS);
  const exists = rows.some(function(x){return String(x.key)===String(key);});
  if (!exists) appendObject_(APP.SHEETS.SETTINGS, {key:key, value:value});
}

/* =========================
   UTILITIES
   ========================= */

function parseBody_(e) {
  if (!e || !e.postData || !e.postData.contents) return {};
  try {
    return JSON.parse(e.postData.contents);
  } catch (err) {
    throw new Error('Body request bukan JSON yang valid.');
  }
}

function hashPassword_(password) {
  const bytes = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,
    String(password),
    Utilities.Charset.UTF_8
  );
  return bytes.map(function(b) {
    const v = b < 0 ? b + 256 : b;
    return ('0' + v.toString(16)).slice(-2);
  }).join('');
}

function now_() {
  return new Date();
}

function formatDate_(value) {
  const d = new Date(value);
  if (isNaN(d.getTime())) return String(value || '');
  return Utilities.formatDate(d, Session.getScriptTimeZone() || 'Asia/Jakarta', 'dd/MM/yyyy HH:mm');
}

function safeError_(err) {
  const msg = err && err.message ? err.message : String(err);
  return msg.length > 300 ? msg.slice(0,300) : msg;
}

function log_(level, message) {
  try {
    setupLogOnly_();
    const sh = getDb_().getSheetByName(APP.SHEETS.LOGS);
    sh.appendRow([new Date(), level, String(message).slice(0,1000)]);
  } catch (e) {}
}

function setupLogOnly_() {
  const ss = getDb_();
  let sh = ss.getSheetByName(APP.SHEETS.LOGS);
  if (!sh) {
    sh = ss.insertSheet(APP.SHEETS.LOGS);
    sh.getRange(1,1,1,3).setValues([['time','level','message']]);
    sh.setFrozenRows(1);
  }
}

function json_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
