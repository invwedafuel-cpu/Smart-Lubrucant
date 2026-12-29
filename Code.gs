/***** INVENTORY WEB APP - GOOGLE APPS SCRIPT *****/
/***** VERSION: STOCK ACCUMULATION UPDATE 2026 *****/

const SPREADSHEET_ID = '1eDrWdRwX_CS-WHBxJWwGDwjQ8PtORuanoGWwpGHqVSk';

const SCHEMAS = {
  Users: ['User_ID','User_Name','Password_Hash','Password_Salt','Name','Email','Role','Active'],
  Items: ['Item_Number','Item_Description','Type','Brand','UoM','Created_At'],
  PO_Price: ['Price_ID','Item_Number','Item_Description','PO_Number','Price_Unit','Effective_Date','Active'],
  Storage: ['Storage_Code','Storage_Name','Location','Organaiser','Active'],
  Issued_Header: ['Header_ID','Week','Actual_Date','MSR_Number','Hub_Storage','Target_Storage','Status','Created_By','Created_At'],
  Issued_Detail: ['Detail_ID','Header_ID','Oracle_Number','Shipment_Number','Item_Number','Item_Description','Type','Brand','Qty_Usage','UoM','Hub_Storage','Organaiser','Price_Unit','Total_Price','Remarks'],
  Received_Header: ['Header_ID','Actual_Date','SJ_Number','SOR_Number','PO_Number','Storage_To','Vendor','Status','Created_By','Created_At'],
  Received_Detail: ['Detail_ID','Header_ID','Oracle_Number','Item_Number','Item_Description','Type','Brand','Qty_Rcv','UoM','Price_Unit','Total_Price','Remarks'],
  Transfer_Header: ['Header_ID','Actual_Date','DD_Number','Unit','Operator','Storage_From','Storage_To','Status','Created_By','Created_At'],
  Transfer_Detail: ['Detail_ID','Header_ID','Item_Number','Item_Description','Type','Brand','Qty','UoM','Remarks'],
  Activity_Log: ['Timestamp','User','Action','Module','Record_ID','Details']
};

/* =====================================================
   BASIC SETUP
===================================================== */

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Inventory Management')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function ss_() {
  return SpreadsheetApp.openById(SPREADSHEET_ID);
}

function initializeApplication() {
  const ss = ss_();

  Object.keys(SCHEMAS).forEach(name => {
    let sh = ss.getSheetByName(name);

    if (!sh) sh = ss.insertSheet(name);

    const lastCol = sh.getLastColumn();

    if (sh.getLastRow() === 0 || lastCol === 0) {
      sh.getRange(1, 1, 1, SCHEMAS[name].length)
        .setValues([SCHEMAS[name]]);
    } else {
      const headers = sh.getRange(1, 1, 1, lastCol)
        .getValues()[0].map(String);

      const missing = SCHEMAS[name].filter(h => !headers.includes(h));

      if (missing.length) {
        sh.getRange(1, lastCol + 1, 1, missing.length)
          .setValues([missing]);
      }
    }

    const width = sh.getLastColumn();

    sh.getRange(1, 1, 1, width)
      .setFontWeight('bold')
      .setBackground('#17365d')
      .setFontColor('#ffffff');

    sh.setFrozenRows(1);
  });

  ensureDefaultAdmin_();

  return {
    ok: true,
    message: 'Inisialisasi selesai. Kolom lama dipertahankan.'
  };
}

/* =====================================================
   AUTHENTICATION
===================================================== */

function hashPassword_(password, salt) {
  const bytes = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,
    String(salt) + '|' + String(password),
    Utilities.Charset.UTF_8
  );

  return bytes.map(b =>
    ('0' + ((b + 256) % 256).toString(16)).slice(-2)
  ).join('');
}

function ensureDefaultAdmin_() {
  const users = rows_('Users');

  if (!users.some(x => String(x.User_Name || '').trim())) {
    const salt = id_();

    append_('Users', {
      User_ID: id_(),
      User_Name: 'admin',
      Password_Hash: hashPassword_('Admin123!', salt),
      Password_Salt: salt,
      Name: 'Administrator',
      Email: '',
      Role: 'Admin',
      Active: true
    });
  }
}

function loginUser(username, password) {
  const u = rows_('Users').find(x =>
    String(x.User_Name).toLowerCase() ===
      String(username || '').trim().toLowerCase() &&
    active_(x.Active)
  );

  if (!u || hashPassword_(password, u.Password_Salt) !== String(u.Password_Hash)) {
    throw new Error('User Name atau Password salah.');
  }

  const token = id_();
  const session = {
    user: u.User_Name,
    role: u.Role,
    expiresAt: Date.now() + 30 * 24 * 60 * 60 * 1000
  };

  // Keep the session server-side for 30 days so browser restarts do not force login.
  PropertiesService.getScriptProperties().setProperty(
    'inv_session_' + token,
    JSON.stringify(session)
  );
  CacheService.getScriptCache().put(
    'inv_session_' + token,
    JSON.stringify(session),
    21600
  );

  return {
    ok: true,
    token: token,
    user: u.User_Name,
    role: u.Role
  };
}

function logoutUser(token) {
  if (token) {
    CacheService.getScriptCache().remove('inv_session_' + token);
    PropertiesService.getScriptProperties().deleteProperty('inv_session_' + token);
  }
  return { ok: true };
}

function requireAuth_(token) {
  if (!token) {
    throw new Error('Sesi login berakhir. Silakan login kembali.');
  }

  const key = 'inv_session_' + token;
  const props = PropertiesService.getScriptProperties();
  let raw = props.getProperty(key);

  // Backward compatibility for tokens issued before persistent sessions were enabled.
  if (!raw) raw = CacheService.getScriptCache().get(key);
  if (!raw) {
    throw new Error('Sesi login berakhir. Silakan login kembali.');
  }

  const session = JSON.parse(raw);
  if (session.expiresAt && Date.now() > Number(session.expiresAt)) {
    props.deleteProperty(key);
    CacheService.getScriptCache().remove(key);
    throw new Error('Sesi login berakhir. Silakan login kembali.');
  }

  return session;
}

function requireAdmin_(token) {
  const u = requireAuth_(token);

  if (String(u.role).toLowerCase() !== 'admin') {
    throw new Error('Akses ditolak. Fitur ini hanya untuk Admin.');
  }

  return u;
}

function assertCanEditTransaction_(module, id, token) {
  const session = requireAuth_(token);
  const isAdmin = String(session.role).toLowerCase() === 'admin';

  const map = {
    Issued: 'Issued_Header',
    Received: 'Received_Header',
    Transfer: 'Transfer_Header'
  };

  const sh = map[module];

  if (!sh) throw new Error('Modul tidak valid.');

  const h = rows_(sh).find(x => String(x.Header_ID) === String(id));

  if (!h) throw new Error('Transaksi tidak ditemukan.');

  if (h.Status === 'APPROVED' && !isAdmin) {
    throw new Error('Transaksi sudah di-Approval Admin. User tidak boleh mengubah atau menghapus data ini.');
  }

  return { session, header: h };
}

/* =====================================================
   SHEET HELPERS
===================================================== */

function headers_(sh) {
  if (!sh || sh.getLastColumn() === 0) return [];

  return sh.getRange(1, 1, 1, sh.getLastColumn())
    .getValues()[0].map(String);
}

let REQUEST_ROWS_CACHE_ = null;

function rows_(name) {
  if (REQUEST_ROWS_CACHE_ && Object.prototype.hasOwnProperty.call(REQUEST_ROWS_CACHE_, name)) {
    return REQUEST_ROWS_CACHE_[name];
  }

  const sh = ss_().getSheetByName(name);

  if (!sh || sh.getLastRow() < 2) return [];

  const h = headers_(sh);
  const v = sh.getRange(2, 1, sh.getLastRow() - 1, h.length).getValues();

  return v.map(r => {
    const o = {};

    h.forEach((k, i) => {
      o[k] = r[i] instanceof Date
        ? Utilities.formatDate(r[i], Session.getScriptTimeZone(), 'yyyy-MM-dd')
        : r[i];
    });

    return o;
  });
}

function append_(name, obj) {
  const sh = ss_().getSheetByName(name);

  if (!sh) {
    throw new Error('Sheet ' + name + ' belum ada. Jalankan initializeApplication().');
  }

  const h = headers_(sh);

  sh.appendRow(h.map(k => obj[k] === undefined ? '' : obj[k]));
}

function updateById_(name, key, id, obj) {
  const sh = ss_().getSheetByName(name);
  const h = headers_(sh);
  const vals = sh.getDataRange().getValues();
  const ix = h.indexOf(key);

  if (ix < 0) return false;

  for (let r = 1; r < vals.length; r++) {
    if (String(vals[r][ix]) === String(id)) {
      h.forEach((k, c) => {
        if (obj[k] !== undefined) {
          sh.getRange(r + 1, c + 1).setValue(obj[k]);
        }
      });

      return true;
    }
  }

  return false;
}

function deleteRowsBy_(name, key, id) {
  const sh = ss_().getSheetByName(name);
  const h = headers_(sh);
  const ix = h.indexOf(key);

  if (ix < 0) return;

  const v = sh.getDataRange().getValues();

  for (let r = v.length - 1; r >= 1; r--) {
    if (String(v[r][ix]) === String(id)) {
      sh.deleteRow(r + 1);
    }
  }
}

function id_() {
  return Utilities.getUuid();
}

function user_() {
  return Session.getActiveUser().getEmail() || 'Unknown';
}

function log_(action, module, id, details) {
  append_('Activity_Log', {
    Timestamp: new Date(),
    User: user_(),
    Action: action,
    Module: module,
    Record_ID: id,
    Details: details || ''
  });
}

function active_(a) {
  return String(a).toUpperCase() !== 'FALSE' && String(a) !== '0';
}

/* =====================================================
   INITIAL DATA
===================================================== */

// Small authenticated response so the user can enter the app immediately.
// Full transaction history is loaded separately in the background.
function getLoginShellData(token) {
  const session = requireAuth_(token);
  return {
    user: session.user,
    role: session.role,
    isAdmin: String(session.role).toLowerCase() === 'admin',
    items: rows_('Items'),
    prices: [],
    storages: rows_('Storage').filter(x => active_(x.Active)),
    issued: [],
    received: [],
    transfers: [],
    stock: []
  };
}

function getInitialData(token) {
  const session = requireAuth_(token);
  const isAdmin = String(session.role).toLowerCase() === 'admin';

  // Read only sheets required to build the first screen. In particular,
  // do not scan Activity_Log during login: it can grow indefinitely and is
  // not used by the dashboard's initial data payload.
  const initialSheets = [
    'Items', 'PO_Price', 'Storage',
    'Issued_Header', 'Issued_Detail',
    'Received_Header', 'Received_Detail',
    'Transfer_Header', 'Transfer_Detail'
  ];
  const ss = ss_();
  const snapshot = {};
  initialSheets.forEach(name => {
    const sh = ss.getSheetByName(name);
    if (!sh || sh.getLastRow() < 2 || sh.getLastColumn() === 0) {
      snapshot[name] = [];
      return;
    }

    const headers = headers_(sh);
    const values = sh.getRange(2, 1, sh.getLastRow() - 1, headers.length).getValues();
    snapshot[name] = values.map(row => {
      const obj = {};
      headers.forEach((key, index) => {
        obj[key] = row[index] instanceof Date
          ? Utilities.formatDate(row[index], Session.getScriptTimeZone(), 'yyyy-MM-dd')
          : row[index];
      });
      return obj;
    });
  });

  REQUEST_ROWS_CACHE_ = snapshot;
  try {
    return {
      user: session.user,
      role: session.role,
      isAdmin: isAdmin,
      items: rows_('Items'),
      prices: isAdmin ? rows_('PO_Price').filter(x => active_(x.Active)) : [],
      storages: rows_('Storage').filter(x => active_(x.Active)),
      issued: getTransactionRows_('Issued'),
      received: getTransactionRows_('Received'),
      transfers: getTransactionRows_('Transfer'),
      stock: calculateStock_()
    };
  } finally {
    REQUEST_ROWS_CACHE_ = null;
  }
}

/* =====================================================
   TRANSACTION DISPLAY
===================================================== */

function getTransactionRows_(module) {
  const cfg = {
    Issued: ['Issued_Header', 'Issued_Detail'],
    Received: ['Received_Header', 'Received_Detail'],
    Transfer: ['Transfer_Header', 'Transfer_Detail']
  }[module];

  if (!cfg) return [];

  const hs = rows_(cfg[0]);
  const ds = rows_(cfg[1]);

  const items = {};
  rows_('Items').forEach(x => items[String(x.Item_Number)] = x);

  const stores = {};
  rows_('Storage').forEach(x => stores[String(x.Storage_Code)] = x);

  // Group details once. Avoid scanning the entire detail sheet for every header.
  const detailsByHeader = {};
  ds.forEach(d => {
    const key = String(d.Header_ID);
    if (!detailsByHeader[key]) detailsByHeader[key] = [];
    detailsByHeader[key].push(d);
  });

  const out = [];

  hs.forEach(h => {
    const headerDetails = detailsByHeader[String(h.Header_ID)] || [];
    headerDetails.forEach(d => {
        const it = items[d.Item_Number] || {};

        const st = stores[
          h.Target_Storage || h.Hub_Storage ||
          h.Storage_To || h.Storage_From
        ] || {};

        const base = {
          Header_ID: h.Header_ID,
          Detail_ID: d.Detail_ID,
          Status: h.Status
        };

        if (module === 'Issued') {
          out.push({
            ...base,
            Week: h.Week,
            Monthly: h.Actual_Date ? String(h.Actual_Date).slice(0, 7) : '',
            Actual_Date: h.Actual_Date,
            MSR_Number: h.MSR_Number,
            Oracle_Number: d.Oracle_Number,
            Shipment_Number: d.Shipment_Number,
            Item_Number: d.Item_Number,
            Item_Description: it.Item_Description || d.Item_Description,
            Type: it.Type || d.Type,
            Brand: it.Brand || d.Brand,
            Qty_Usage: d.Qty_Usage,
            UoM: it.UoM || d.UoM,
            Hub_Storage: h.Hub_Storage,
            Organaiser: d.Organaiser || st.Organaiser,
            Price_Unit: d.Price_Unit,
            Total_Price: d.Total_Price,
            Remarks: d.Remarks
          });
        }

        if (module === 'Received') {
          out.push({
            ...base,
            Actual_Date: h.Actual_Date,
            Oracle_Number: d.Oracle_Number,
            SJ_Number: h.SJ_Number,
            SOR_Number: h.SOR_Number,
            PO_Number: h.PO_Number,
            Storage_To: h.Storage_To,
            Vendor: h.Vendor,
            Item_Number: d.Item_Number,
            Item_Description: it.Item_Description || d.Item_Description,
            Type: it.Type || d.Type,
            Brand: it.Brand || d.Brand,
            Qty_Rcv: d.Qty_Rcv,
            UoM: it.UoM || d.UoM,
            Price_Unit: d.Price_Unit,
            Total_Price: d.Total_Price,
            Remarks: d.Remarks
          });
        }

        if (module === 'Transfer') {
          out.push({
            ...base,
            Actual_Date: h.Actual_Date,
            DD_Number: h.DD_Number,
            Unit: h.Unit,
            Operator: h.Operator,
            Storage_From: h.Storage_From,
            Storage_To: h.Storage_To,
            Item_Number: d.Item_Number,
            Item_Description: it.Item_Description || d.Item_Description,
            Type: it.Type || d.Type,
            Brand: it.Brand || d.Brand,
            Qty: d.Qty,
            UoM: it.UoM || d.UoM,
            Remarks: d.Remarks
          });
        }
      });
  });

  return out;
}

/* =====================================================
   MASTER ITEM
===================================================== */

function saveMasterItem(p, token) {
  requireAdmin_(token);

  if (!p.Item_Number) throw new Error('Item Number wajib diisi.');

  const old = rows_('Items').find(
    x => String(x.Item_Number) === String(p.Item_Number)
  );

  const obj = {
    Item_Number: p.Item_Number,
    Item_Description: p.Item_Description || '',
    Type: p.Type || '',
    Brand: p.Brand || '',
    UoM: p.UoM || '',
    Created_At: old ? old.Created_At : new Date()
  };

  if (old) {
    updateById_('Items', 'Item_Number', p.Item_Number, obj);
  } else {
    append_('Items', obj);
  }

  log_('SAVE', 'Item', p.Item_Number, 'Master item');

  return { ok: true, message: 'Item berhasil disimpan.' };
}

function deleteMasterItem(itemNumber, token) {
  requireAdmin_(token);

  if (
    rows_('Issued_Detail').some(x => String(x.Item_Number) === String(itemNumber)) ||
    rows_('Received_Detail').some(x => String(x.Item_Number) === String(itemNumber)) ||
    rows_('Transfer_Detail').some(x => String(x.Item_Number) === String(itemNumber))
  ) {
    throw new Error('Item sudah digunakan dalam transaksi dan tidak dapat dihapus.');
  }

  const sh = ss_().getSheetByName('Items');
  const h = headers_(sh);
  const ix = h.indexOf('Item_Number');
  const v = sh.getDataRange().getValues();

  for (let r = v.length - 1; r >= 1; r--) {
    if (String(v[r][ix]) === String(itemNumber)) {
      sh.deleteRow(r + 1);
    }
  }

  log_('DELETE', 'Item', itemNumber, 'Master item');

  return { ok: true, message: 'Item dihapus.' };
}

/* =====================================================
   PO PRICE
===================================================== */

function savePOPrice(p, token) {
  requireAdmin_(token);

  if (!p.Item_Number || !p.PO_Number) {
    throw new Error('Item Number dan PO Number wajib diisi.');
  }

  const it = rows_('Items').find(
    x => String(x.Item_Number) === String(p.Item_Number)
  );

  if (!it) throw new Error('Item Number tidak ditemukan di master Item.');

  const existing = rows_('PO_Price').find(x =>
    String(x.Item_Number) === String(p.Item_Number) &&
    String(x.PO_Number) === String(p.PO_Number) &&
    String(x.Effective_Date) === String(p.Effective_Date)
  );

  const pid = existing ? existing.Price_ID : id_();

  const obj = {
    Price_ID: pid,
    Item_Number: p.Item_Number,
    Item_Description: it.Item_Description,
    PO_Number: p.PO_Number,
    Price_Unit: Number(p.Price_Unit || 0),
    Effective_Date: p.Effective_Date || new Date(),
    Active: true
  };

  if (existing) {
    updateById_('PO_Price', 'Price_ID', pid, obj);
  } else {
    append_('PO_Price', obj);
  }

  log_('SAVE', 'PO Price', pid, 'PO ' + p.PO_Number);

  return { ok: true, message: 'Harga PO berhasil disimpan.' };
}

function deletePOPrice(priceId, token) {
  requireAdmin_(token);

  deleteRowsBy_('PO_Price', 'Price_ID', priceId);

  log_('DELETE', 'PO Price', priceId, 'Master PO price');

  return { ok: true, message: 'PO Price dihapus.' };
}

/* =====================================================
   STORAGE
===================================================== */

function saveStorage(p, token) {
  requireAdmin_(token);

  const code = String(p.Storage_Code || '').trim();

  if (!code) throw new Error('Storage Code wajib diisi.');

  const all = rows_('Storage');

  const old = all.find(
    x => String(x.Storage_Code || '').trim().toUpperCase() === code.toUpperCase()
  );

  const obj = {
    Storage_Code: old ? old.Storage_Code : code,
    Storage_Name: String(p.Storage_Name || '').trim(),
    Location: String(p.Location || '').trim(),
    Organaiser: String(p.Organaiser || '').trim(),
    Active: true
  };

  if (old) {
    updateById_('Storage', 'Storage_Code', old.Storage_Code, obj);
  } else {
    append_('Storage', obj);
  }

  log_(old ? 'UPDATE' : 'ADD', 'Storage', obj.Storage_Code, 'Master storage');

  return {
    ok: true,
    message: old
      ? 'Data Storage berhasil diperbarui.'
      : 'Storage baru berhasil ditambahkan.'
  };
}

/* =====================================================
   ITEM INFO & PRICE LOOKUP
===================================================== */

function itemInfo_(num, po) {
  const it = rows_('Items').find(
    x => String(x.Item_Number) === String(num)
  );

  if (!it) {
    throw new Error('Item Number ' + num + ' tidak ditemukan di master Item.');
  }

  return {
    item: it,
    price: findPrice_(num, po)
  };
}

function findPrice_(num, po) {
  const a = rows_('PO_Price').filter(x =>
    String(x.Item_Number) === String(num) &&
    active_(x.Active) &&
    (!po || String(x.PO_Number) === String(po))
  );

  a.sort((x, y) =>
    String(y.Effective_Date).localeCompare(String(x.Effective_Date))
  );

  return a[0] || null;
}

/* =====================================================
   ISSUED
===================================================== */

function saveIssued(p, token) {
  requireAuth_(token);

  if (p.Header_ID) {
    assertCanEditTransaction_('Issued', p.Header_ID, token);
  }

  if (!p.Week || !p.Actual_Date || !p.MSR_Number || !p.Hub_Storage) {
    throw new Error('Week, Actual Date, MSR Number, dan HUB-STORAGE wajib diisi.');
  }

  if (!['WST01', 'WST02'].includes(String(p.Hub_Storage).toUpperCase())) {
    throw new Error('HUB-STORAGE hanya boleh WST01 atau WST02.');
  }

  if (!p.details || !p.details.length) {
    throw new Error('Minimal satu detail item.');
  }

  const issueStorage =
    String(p.Hub_Storage).toUpperCase() === 'WST01'
      ? 'HUBWHW1'
      : 'HUBWHW2';

  const hid = p.Header_ID || id_();

  const h = {
    Header_ID: hid,
    Week: p.Week,
    Actual_Date: p.Actual_Date,
    MSR_Number: p.MSR_Number,
    Hub_Storage: p.Hub_Storage,
    Target_Storage: issueStorage,
    Status: 'PENDING',
    Created_By: user_(),
    Created_At: new Date()
  };

  if (p.Header_ID) {
    updateById_('Issued_Header', 'Header_ID', hid, h);
  } else {
    append_('Issued_Header', h);
  }

  if (p.Header_ID) {
    deleteRowsBy_('Issued_Detail', 'Header_ID', hid);
  }

  const st = rows_('Storage').find(
    x => String(x.Storage_Code) === issueStorage
  ) || {};

  p.details.forEach(d => {
    const q = Number(d.Qty_Usage);

    if (!d.Item_Number || !(q > 0)) {
      throw new Error('Item Number dan Qty Usage harus valid.');
    }

    const x = itemInfo_(d.Item_Number);
    const price = x.price ? Number(x.price.Price_Unit) : 0;

    append_('Issued_Detail', {
      Detail_ID: id_(),
      Header_ID: hid,
      Oracle_Number: d.Oracle_Number || '',
      Shipment_Number: d.Shipment_Number || '',
      Item_Number: d.Item_Number,
      Item_Description: x.item.Item_Description,
      Type: x.item.Type,
      Brand: x.item.Brand,
      Qty_Usage: q,
      UoM: x.item.UoM,
      Hub_Storage: issueStorage,
      Organaiser: st.Organaiser || '',
      Price_Unit: price,
      Total_Price: q * price,
      Remarks: d.Remarks || ''
    });
  });

  log_(p.Header_ID ? 'EDIT' : 'ADD', 'Issued', hid, 'Saved PENDING');

  return {
    ok: true,
    message: 'Issued tersimpan dengan status PENDING.'
  };
}

/* =====================================================
   RECEIVED
===================================================== */

function saveReceived(p, token) {
  requireAdmin_(token);

  if (
    !p.Actual_Date || !p.SJ_Number || !p.SOR_Number ||
    !p.PO_Number || !p.Storage_To || !p.Vendor
  ) {
    throw new Error('Date, SJ Number, SOR Number, PO Number, Storage To, dan Vendor wajib diisi.');
  }

  if (!['HUBWHW1', 'HUBWHW2'].includes(String(p.Storage_To).toUpperCase())) {
    throw new Error('Storage To hanya boleh HUBWHW1 atau HUBWHW2.');
  }

  if (!p.details || !p.details.length) {
    throw new Error('Minimal satu detail item.');
  }

  const hid = p.Header_ID || id_();

  const h = {
    Header_ID: hid,
    Actual_Date: p.Actual_Date,
    SJ_Number: p.SJ_Number,
    SOR_Number: p.SOR_Number,
    PO_Number: p.PO_Number,
    Storage_To: p.Storage_To,
    Vendor: p.Vendor,
    Status: 'PENDING',
    Created_By: user_(),
    Created_At: new Date()
  };

  if (p.Header_ID) {
    updateById_('Received_Header', 'Header_ID', hid, h);
  } else {
    append_('Received_Header', h);
  }

  if (p.Header_ID) {
    deleteRowsBy_('Received_Detail', 'Header_ID', hid);
  }

  p.details.forEach(d => {
    const q = Number(d.Qty_Rcv);

    if (!d.Item_Number || !(q > 0)) {
      throw new Error('Item Number dan Qty Rcv harus valid.');
    }

    const x = itemInfo_(d.Item_Number, p.PO_Number);
    const price = x.price ? Number(x.price.Price_Unit) : 0;

    append_('Received_Detail', {
      Detail_ID: id_(),
      Header_ID: hid,
      Oracle_Number: d.Oracle_Number || '',
      Item_Number: d.Item_Number,
      Item_Description: x.item.Item_Description,
      Type: x.item.Type,
      Brand: x.item.Brand,
      Qty_Rcv: q,
      UoM: x.item.UoM,
      Price_Unit: price,
      Total_Price: q * price,
      Remarks: d.Remarks || ''
    });
  });

  log_(p.Header_ID ? 'EDIT' : 'ADD', 'Received', hid, 'Saved PENDING');

  return {
    ok: true,
    message: 'Received tersimpan dengan status PENDING.'
  };
}

/* =====================================================
   TRANSFER
===================================================== */

function saveTransfer(p, token) {
  requireAuth_(token);

  if (p.Header_ID) {
    assertCanEditTransaction_('Transfer', p.Header_ID, token);
  }

  if (
    !p.Actual_Date || !p.DD_Number || !p.Unit ||
    !p.Operator || !p.Storage_From || !p.Storage_To
  ) {
    throw new Error('Semua data header Transfer wajib diisi.');
  }

  if (p.Storage_From === p.Storage_To) {
    throw new Error('Storage From dan Storage To tidak boleh sama.');
  }

  if (!p.details || !p.details.length) {
    throw new Error('Minimal satu detail item.');
  }

  const hid = p.Header_ID || id_();

  const h = {
    Header_ID: hid,
    Actual_Date: p.Actual_Date,
    DD_Number: p.DD_Number,
    Unit: p.Unit,
    Operator: p.Operator,
    Storage_From: p.Storage_From,
    Storage_To: p.Storage_To,
    Status: 'PENDING',
    Created_By: user_(),
    Created_At: new Date()
  };

  if (p.Header_ID) {
    updateById_('Transfer_Header', 'Header_ID', hid, h);
  } else {
    append_('Transfer_Header', h);
  }

  if (p.Header_ID) {
    deleteRowsBy_('Transfer_Detail', 'Header_ID', hid);
  }

  p.details.forEach(d => {
    const q = Number(d.Qty);

    if (!d.Item_Number || !(q > 0)) {
      throw new Error('Item Number dan Qty harus valid.');
    }

    const x = itemInfo_(d.Item_Number);

    append_('Transfer_Detail', {
      Detail_ID: id_(),
      Header_ID: hid,
      Item_Number: d.Item_Number,
      Item_Description: x.item.Item_Description,
      Type: x.item.Type,
      Brand: x.item.Brand,
      Qty: q,
      UoM: x.item.UoM,
      Remarks: d.Remarks || ''
    });
  });

  log_(p.Header_ID ? 'EDIT' : 'ADD', 'Transfer', hid, 'Saved PENDING');

  return {
    ok: true,
    message: 'Transfer tersimpan PENDING. Stok berubah setelah disetujui.'
  };
}

/* =====================================================
   APPROVAL & DELETE TRANSACTION
===================================================== */


/* ADMIN APPROVAL BY TRANSACTION REFERENCE */
function approvalConfig_(module) {
 const configs={Issued:{header:'Issued_Header',detail:'Issued_Detail',reference:'MSR_Number',quantity:'Qty_Usage'},Received:{header:'Received_Header',detail:'Received_Detail',reference:'SJ_Number',quantity:'Qty_Rcv'},Transfer:{header:'Transfer_Header',detail:'Transfer_Detail',reference:'DD_Number',quantity:'Qty'}};
 const cfg=configs[module];if(!cfg)throw new Error('Modul approval tidak valid.');return cfg;
}
function findTransactionForApproval(module,reference,token){
 requireAdmin_(token);const cfg=approvalConfig_(module),ref=String(reference||'').trim();if(!ref)throw new Error('Nomor transaksi wajib diisi.');
 const matches=rows_(cfg.header).filter(h=>String(h[cfg.reference]||'').trim().toLowerCase()===ref.toLowerCase());
 if(!matches.length)throw new Error('Transaksi tidak ditemukan.');if(matches.length>1)throw new Error('Nomor transaksi tidak unik.');
 const header=matches[0],items={};rows_('Items').forEach(x=>items[String(x.Item_Number)]=x);
 const details=rows_(cfg.detail).filter(d=>String(d.Header_ID)===String(header.Header_ID)).map(d=>{const it=items[String(d.Item_Number)]||{};return {Item_Number:d.Item_Number,Item_Description:it.Item_Description||d.Item_Description||'',Type:it.Type||d.Type||'',Brand:it.Brand||d.Brand||'',Qty:Number(d[cfg.quantity]||0),UoM:it.UoM||d.UoM||'',Remarks:d.Remarks||''};});
 if(!details.length)throw new Error('Transaksi belum memiliki detail item.');
 return {ok:true,module:module,reference:header[cfg.reference],status:header.Status||'PENDING',header:header,items:details};
}
function reviewTransactionByReference(module,reference,decision,token){
 requireAdmin_(token);if(!['APPROVED','REJECTED'].includes(decision))throw new Error('Keputusan approval tidak valid.');
 const cfg=approvalConfig_(module),ref=String(reference||'').trim();if(!ref)throw new Error('Nomor transaksi wajib diisi.');
 const matches=rows_(cfg.header).filter(h=>String(h[cfg.reference]||'').trim().toLowerCase()===ref.toLowerCase());
 if(!matches.length)throw new Error('Transaksi tidak ditemukan.');if(matches.length>1)throw new Error('Nomor transaksi tidak unik.');
 return reviewTransaction(module,matches[0].Header_ID,decision,token);
}
function reviewTransaction(module, id, decision, token) {
  requireAdmin_(token);

  const map = {
    Issued: 'Issued_Header',
    Received: 'Received_Header',
    Transfer: 'Transfer_Header'
  };

  const sheet = map[module];

  if (!sheet) throw new Error('Modul tidak valid.');

  if (!['APPROVED', 'REJECTED'].includes(decision)) {
    throw new Error('Keputusan tidak valid.');
  }

  if (!updateById_(sheet, 'Header_ID', id, { Status: decision })) {
    throw new Error('Transaksi tidak ditemukan.');
  }

  log_('REVIEW', module, id, decision);

  return {
    ok: true,
    message: 'Transaksi ' + decision + '.'
  };
}

function deleteTransaction(module, id, token) {
  assertCanEditTransaction_(module, id, token);

  const map = {
    Issued: ['Issued_Header', 'Issued_Detail'],
    Received: ['Received_Header', 'Received_Detail'],
    Transfer: ['Transfer_Header', 'Transfer_Detail']
  };

  const a = map[module];

  if (!a) throw new Error('Modul tidak valid.');

  deleteRowsBy_(a[1], 'Header_ID', id);
  deleteRowsBy_(a[0], 'Header_ID', id);

  log_('DELETE', module, id, 'Transaction deleted');

  return {
    ok: true,
    message: 'Transaksi dihapus.'
  };
}

/* =====================================================
   STOCK CALCULATION - FULL ACCUMULATION
   STOCK SOURCE:
   1. HUBWHW1
   2. HUBWHW2
   3. ALL STOCK dihitung di tampilan Index.html

   Hanya transaksi APPROVED yang dihitung.
   Semua transaksi sepanjang periode diakumulasikan.
===================================================== */

function calculateStock_() {
  const TARGET_STORAGES = ['HUBWHW1', 'HUBWHW2'];
  const items = rows_('Items');
  const itemsByNumber = {};
  items.forEach(item => {
    itemsByNumber[String(item.Item_Number)] = item;
  });
  const balances = {};

  function normalizeStorage_(value) {
    const s = String(value || '').trim().toUpperCase();

    if (s === 'WST01') return 'HUBWHW1';
    if (s === 'WST02') return 'HUBWHW2';

    return s;
  }

  function getBalance(storage, itemNumber) {
    const store = normalizeStorage_(storage);

    if (!TARGET_STORAGES.includes(store)) return null;

    const key = store + '|' + String(itemNumber);

    if (!balances[key]) {
      const item = itemsByNumber[String(itemNumber)] || {};

      balances[key] = {
        Storage_Code: store,
        Item_Number: item.Item_Number || itemNumber,
        Item_Description: item.Item_Description || '',
        Type: item.Type || '',
        Brand: item.Brand || '',
        UoM: item.UoM || '',
        Received: 0,
        Issued: 0,
        Transfer_In: 0,
        Transfer_Out: 0,
        SOH: 0
      };
    }

    return balances[key];
  }

  // Buat baris untuk seluruh item master pada kedua storage.
  // Item tanpa transaksi tetap muncul dengan nilai 0.
  items.forEach(item => {
    TARGET_STORAGES.forEach(storage => {
      getBalance(storage, item.Item_Number);
    });
  });

  // ISSUED: hanya header APPROVED.
  const issuedHeaders = {};
  rows_('Issued_Header').forEach(h => {
    if (String(h.Status).toUpperCase() === 'APPROVED') {
      issuedHeaders[h.Header_ID] = h;
    }
  });

  rows_('Issued_Detail').forEach(d => {
    const h = issuedHeaders[d.Header_ID];

    if (!h) return;

    const storage = normalizeStorage_(
      h.Target_Storage || h.Hub_Storage
    );

    const balance = getBalance(storage, d.Item_Number);

    if (balance) {
      balance.Issued += Number(d.Qty_Usage || 0);
    }
  });

  // RECEIVED: hanya header APPROVED.
  const receivedHeaders = {};

  rows_('Received_Header').forEach(h => {
    if (String(h.Status).toUpperCase() === 'APPROVED') {
      receivedHeaders[h.Header_ID] = h;
    }
  });

  rows_('Received_Detail').forEach(d => {
    const h = receivedHeaders[d.Header_ID];

    if (!h) return;

    const storage = normalizeStorage_(h.Storage_To);
    const balance = getBalance(storage, d.Item_Number);

    if (balance) {
      balance.Received += Number(d.Qty_Rcv || 0);
    }
  });

  // TRANSFER: hanya header APPROVED.
  const transferHeaders = {};

  rows_('Transfer_Header').forEach(h => {
    if (String(h.Status).toUpperCase() === 'APPROVED') {
      transferHeaders[h.Header_ID] = h;
    }
  });

  rows_('Transfer_Detail').forEach(d => {
    const h = transferHeaders[d.Header_ID];

    if (!h) return;

    const qty = Number(d.Qty || 0);
    const fromStorage = normalizeStorage_(h.Storage_From);
    const toStorage = normalizeStorage_(h.Storage_To);

    const fromBalance = getBalance(fromStorage, d.Item_Number);
    const toBalance = getBalance(toStorage, d.Item_Number);

    if (fromBalance) {
      fromBalance.Transfer_Out += qty;
    }

    if (toBalance) {
      toBalance.Transfer_In += qty;
    }
  });

  const result = Object.values(balances);

  result.forEach(x => {
    x.SOH =
      Number(x.Received || 0) +
      Number(x.Transfer_In || 0) -
      Number(x.Issued || 0) -
      Number(x.Transfer_Out || 0);
  });

  result.sort((a, b) => {
    const c = a.Storage_Code.localeCompare(b.Storage_Code);

    if (c !== 0) return c;

    return String(a.Item_Number).localeCompare(
      String(b.Item_Number),
      undefined,
      { numeric: true }
    );
  });

  return result;
}

/* =====================================================
   EXPORT EXCEL / PDF
===================================================== */

function exportTableFile(payload, token) {
  requireAuth_(token);

  if (!payload || !payload.headers || !payload.rows) {
    throw new Error('Data export tidak valid.');
  }

  const type = String(payload.type || 'xlsx').toLowerCase();

  if (type !== 'xlsx' && type !== 'pdf') {
    throw new Error('Format export tidak didukung.');
  }

  const title = String(payload.title || 'Inventory')
    .replace(/[\\/:*?"<>|]/g, '_')
    .substring(0, 80);

  const values = [payload.headers.map(String)].concat(
    payload.rows.map(r => r.map(v => v == null ? '' : String(v)))
  );

  const temp = SpreadsheetApp.create(
    'TEMP_EXPORT_' + title + '_' + new Date().getTime()
  );

  try {
    const sh = temp.getSheets()[0];
    sh.setName('Data');

    if (values.length && values[0].length) {
      sh.getRange(1, 1, values.length, values[0].length)
        .setValues(values);

      sh.getRange(1, 1, 1, values[0].length)
        .setFontWeight('bold')
        .setBackground('#17365d')
        .setFontColor('#ffffff');

      sh.setFrozenRows(1);
      sh.getDataRange().setWrap(true);
      sh.autoResizeColumns(1, values[0].length);
    }

    SpreadsheetApp.flush();

    const url =
      'https://docs.google.com/spreadsheets/d/' +
      temp.getId() +
      '/export?format=' +
      type +
      (type === 'pdf'
        ? '&size=A4&portrait=false&fitw=true&sheetnames=false&printtitle=false&pagenumbers=true&gridlines=true&fzr=true'
        : '');

    const response = UrlFetchApp.fetch(url, {
      headers: {
        Authorization: 'Bearer ' + ScriptApp.getOAuthToken()
      },
      muteHttpExceptions: true
    });

    if (response.getResponseCode() !== 200) {
      throw new Error(
        'Gagal membuat file export. HTTP ' + response.getResponseCode()
      );
    }

    const blob = response.getBlob();

    return {
      filename: title + '.' + type,
      mimeType: type === 'pdf'
        ? 'application/pdf'
        : 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      base64: Utilities.base64Encode(blob.getBytes())
    };

  } finally {
    DriveApp.getFileById(temp.getId()).setTrashed(true);
  }
}

/* =====================================================
   USER MANAGEMENT
===================================================== */

function changeMyPassword(oldPassword, newPassword, token) {
  requireAuth_(token);

  if (!newPassword || String(newPassword).length < 8) {
    throw new Error('Password baru minimal 8 karakter.');
  }

  const session = requireAuth_(token);

  const u = rows_('Users').find(
    x => String(x.User_Name) === String(session.user)
  );

  if (
    !u ||
    hashPassword_(oldPassword, u.Password_Salt) !== String(u.Password_Hash)
  ) {
    throw new Error('Password saat ini tidak sesuai.');
  }

  const salt = id_();

  updateById_('Users', 'User_ID', u.User_ID, {
    Password_Salt: salt,
    Password_Hash: hashPassword_(newPassword, salt)
  });

  return {
    ok: true,
    message: 'Password berhasil diubah.'
  };
}

function listUsers(token) {
  requireAdmin_(token);

  return rows_('Users').map(u => ({
    User_ID: u.User_ID,
    User_Name: u.User_Name,
    Name: u.Name,
    Email: u.Email,
    Role: u.Role,
    Active: u.Active
  }));
}

function createUser(p, token) {
  requireAdmin_(token);

  const username = String(p.User_Name || '').trim();
  const password = String(p.Password || '');

  if (!username) throw new Error('User Name wajib diisi.');

  if (password.length < 8) {
    throw new Error('Password minimal 8 karakter.');
  }

  if (rows_('Users').some(
    x => String(x.User_Name).toLowerCase() === username.toLowerCase()
  )) {
    throw new Error('User Name sudah digunakan.');
  }

  const salt = id_();

  append_('Users', {
    User_ID: id_(),
    User_Name: username,
    Password_Hash: hashPassword_(password, salt),
    Password_Salt: salt,
    Name: String(p.Name || username),
    Email: String(p.Email || ''),
    Role: 'User',
    Active: true
  });

  log_('CREATE', 'User', username, 'Akun User dibuat');

  return {
    ok: true,
    message: 'Akun User berhasil dibuat.'
  };
}

function setUserActive(userId, active, token) {
  requireAdmin_(token);

  const u = rows_('Users').find(
    x => String(x.User_ID) === String(userId)
  );

  if (!u) throw new Error('User tidak ditemukan.');

  if (String(u.Role).toLowerCase() === 'admin') {
    throw new Error('Status akun Admin tidak dapat diubah dari menu ini.');
  }

  updateById_('Users', 'User_ID', userId, {
    Active: !!active
  });

  log_('UPDATE', 'User', u.User_Name, active ? 'Aktif' : 'Nonaktif');

  return {
    ok: true,
    message: 'Status akun diperbarui.'
  };
}