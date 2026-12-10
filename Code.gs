// TOTAL CONTROL NIGERIA LIMITED — GOOGLE APPS SCRIPT BACKEND
// Deploy this project as a Web App. The HTML file in Apps Script must be named "index".

const APP = {
  TITLE: 'Total Control Nigeria Limited',
  DATABASE_NAME: 'Total Control Nigeria Database',
  SHEETS: ['Users','Enquiries','Visits','Activity','Settings','Admins'],
  INITIAL_ADMIN_PASSWORD: 'TCNL!Start-2026#Control'
};

const HEADERS = {
  Users: ['id','name','email','passwordHash','createdAt','status'],
  Enquiries: ['id','name','phone','email','service','message','createdAt','status'],
  Visits: ['id','page','createdAt'],
  Activity: ['id','event','detail','createdAt'],
  Settings: ['key','value'],
  Admins: ['passwordHash','salt','createdAt']
};

function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle(APP.TITLE)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * Run setupSystem() once from the Apps Script editor.
 * It creates and connects the Google Sheets database automatically.
 * It does not overwrite an existing administrator password.
 */
function setupSystem() {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const props = PropertiesService.getScriptProperties();
    let databaseId = props.getProperty('DATABASE_ID');
    let spreadsheet;

    if (databaseId) {
      spreadsheet = SpreadsheetApp.openById(databaseId);
    } else {
      spreadsheet = SpreadsheetApp.create(APP.DATABASE_NAME);
      databaseId = spreadsheet.getId();
      props.setProperty('DATABASE_ID', databaseId);
    }

    Object.keys(HEADERS).forEach(function(name) {
      let sh = spreadsheet.getSheetByName(name);
      if (!sh) sh = spreadsheet.insertSheet(name);
      if (sh.getLastRow() === 0) {
        sh.getRange(1, 1, 1, HEADERS[name].length).setValues([HEADERS[name]]);
        sh.setFrozenRows(1);
      }
    });

    // Migrate an older email-based administrator sheet without retaining email access.
    const adminSheet = spreadsheet.getSheetByName('Admins');
    const firstCell = String(adminSheet.getRange(1, 1).getValue() || '');
    if (firstCell.toLowerCase() === 'email') {
      adminSheet.clearContents();
      adminSheet.getRange(1, 1, 1, 3).setValues([HEADERS.Admins]);
      adminSheet.setFrozenRows(1);
    }

    if (adminSheet.getLastRow() < 2) {
      const salt = Utilities.getUuid();
      adminSheet.appendRow([hash_(APP.INITIAL_ADMIN_PASSWORD, salt), salt, new Date()]);
      log_('admin_initialized', 'Initial password-only administrator created.');
    }

    log_('system_setup', 'Database and application sheets verified.');
    return {
      ok: true,
      message: 'Database ready. The initial administrator password is the one supplied with the Code.gs file.',
      spreadsheetUrl: spreadsheet.getUrl()
    };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Run this manually only if you need to restore the supplied initial password.
 * It immediately replaces the current administrator password.
 */
function resetAdminPasswordToInitial() {
  const sh = sheet_('Admins');
  const salt = Utilities.getUuid();
  if (sh.getLastRow() < 2) {
    sh.appendRow([hash_(APP.INITIAL_ADMIN_PASSWORD, salt), salt, new Date()]);
  } else {
    sh.getRange(2, 1, 1, 3).setValues([[hash_(APP.INITIAL_ADMIN_PASSWORD, salt), salt, new Date()]]);
  }
  log_('admin_password_reset', 'Administrator password reset using the initial setup credential.');
  return 'Administrator password reset successfully.';
}

function db_() {
  const id = PropertiesService.getScriptProperties().getProperty('DATABASE_ID');
  if (!id) throw new Error('Database is not initialized. Run setupSystem() once in Apps Script.');
  return SpreadsheetApp.openById(id);
}

function sheet_(name) {
  const sh = db_().getSheetByName(name);
  if (!sh) throw new Error('Required database sheet is missing: ' + name + '. Run setupSystem().');
  return sh;
}

function rows_(name) {
  const values = sheet_(name).getDataRange().getValues();
  if (values.length < 2) return [];
  const headers = values.shift().map(String);
  return values.filter(function(row) {
    return row.some(function(value) { return value !== '' && value !== null; });
  }).map(function(row) {
    const item = {};
    headers.forEach(function(key, index) { item[key] = row[index]; });
    return item;
  });
}

function id_() { return Utilities.getUuid(); }
function iso_() { return new Date().toISOString(); }

function hash_(value, salt) {
  const bytes = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,
    String(salt) + '|' + String(value),
    Utilities.Charset.UTF_8
  );
  return bytes.map(function(byte) {
    return ('0' + ((byte + 256) % 256).toString(16)).slice(-2);
  }).join('');
}

function clean_(value, maxLength) {
  let valueText = String(value == null ? '' : value).trim().slice(0, maxLength || 1000);
  // Prevent user-submitted text from being interpreted as a spreadsheet formula.
  if (/^[=+@]/.test(valueText)) valueText = "'" + valueText;
  return valueText;
}

function log_(event, detail) {
  try {
    sheet_('Activity').appendRow([id_(), clean_(event, 100), clean_(detail, 500), iso_()]);
  } catch (error) {
    console.error('Activity log error: ' + error.message);
  }
}

function emailValid_(email) {
  return /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email);
}

function getPublicSettings() {
  const settings = {};
  rows_('Settings').forEach(function(row) { settings[row.key] = row.value; });
  return { ok: true, settings: settings };
}

function saveSettings(data) {
  data = data || {};
  const admin = auth_(data.token);
  if (!admin.ok) return admin;

  const sh = sheet_('Settings');
  const existing = rows_('Settings');
  ['phone','email','address','whatsapp'].forEach(function(key) {
    const value = clean_(data[key], 250);
    const index = existing.findIndex(function(row) { return row.key === key; });
    if (index >= 0) {
      sh.getRange(index + 2, 2).setValue(value);
    } else {
      sh.appendRow([key, value]);
    }
  });
  log_('settings_updated', 'Company contact settings updated.');
  return { ok: true, message: 'Company settings saved.' };
}

function submitEnquiry(data) {
  data = data || {};
  const name = clean_(data.name, 120);
  const phone = clean_(data.phone, 40);
  const message = clean_(data.message, 2500);
  const email = clean_(data.email, 160).toLowerCase();
  const service = clean_(data.service, 120);

  if (!name || !phone || !message) {
    return { ok: false, message: 'Please complete your name, phone number and project details.' };
  }
  if (email && !emailValid_(email)) {
    return { ok: false, message: 'Please enter a valid email address.' };
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    sheet_('Enquiries').appendRow([id_(), name, phone, email, service, message, iso_(), 'New']);
  } finally {
    lock.releaseLock();
  }
  log_('new_enquiry', name + ' · ' + phone);
  return { ok: true, message: 'Enquiry received. Our team can now follow up with you.' };
}

function customerRegister(data) {
  data = data || {};
  const name = clean_(data.name, 120);
  const email = clean_(data.email, 160).toLowerCase();
  const password = String(data.password || '');

  if (!name || !emailValid_(email) || password.length < 8) {
    return { ok: false, message: 'Enter your name, a valid email and a password of at least 8 characters.' };
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    if (rows_('Users').some(function(user) { return String(user.email).toLowerCase() === email; })) {
      return { ok: false, message: 'An account with this email already exists.' };
    }
    const salt = Utilities.getUuid();
    sheet_('Users').appendRow([
      id_(), name, email, hash_(password, salt) + '|' + salt, iso_(), 'Active'
    ]);
  } finally {
    lock.releaseLock();
  }

  log_('customer_registered', email);
  return { ok: true, message: 'Your account has been created. You can now sign in.' };
}

function customerLogin(data) {
  data = data || {};
  const email = clean_(data.email, 160).toLowerCase();
  const password = String(data.password || '');
  const user = rows_('Users').find(function(item) {
    return String(item.email).toLowerCase() === email;
  });

  if (!user || user.status !== 'Active') {
    return { ok: false, message: 'Email or password is incorrect.' };
  }

  const saved = String(user.passwordHash || '').split('|');
  if (saved.length !== 2 || hash_(password, saved[1]) !== saved[0]) {
    return { ok: false, message: 'Email or password is incorrect.' };
  }

  log_('customer_login', email);
  return { ok: true, message: 'Signed in successfully.' };
}

function adminLogin(data) {
  data = data || {};
  const password = String(data.password || '');
  if (!password) return { ok: false, message: 'Enter the administrator password.' };

  const admin = rows_('Admins')[0];
  if (!admin || hash_(password, admin.salt) !== admin.passwordHash) {
    log_('admin_login_failed', 'Password-only login attempt.');
    return { ok: false, message: 'The administrator password is incorrect.' };
  }

  const token = id_() + id_();
  CacheService.getScriptCache().put('admin_' + token, 'admin', 21600);
  log_('admin_login', 'Administrator dashboard opened.');
  return { ok: true, token: token, email: 'Password access' };
}

function auth_(token) {
  const valid = CacheService.getScriptCache().get('admin_' + String(token || ''));
  return valid === 'admin'
    ? { ok: true, email: 'Password access' }
    : { ok: false, message: 'Your administrator session has expired. Please sign in again.' };
}

function adminLogout(data) {
  data = data || {};
  CacheService.getScriptCache().remove('admin_' + String(data.token || ''));
  return { ok: true };
}

function getDashboard(data) {
  data = data || {};
  const admin = auth_(data.token);
  if (!admin.ok) return admin;

  const enquiries = rows_('Enquiries').reverse();
  const customers = rows_('Users').reverse();
  const activity = rows_('Activity').reverse();
  const settings = {};
  rows_('Settings').forEach(function(row) { settings[row.key] = row.value; });

  return {
    ok: true,
    stats: {
      enquiries: enquiries.length,
      customers: customers.length,
      visits: Math.max(0, sheet_('Visits').getLastRow() - 1)
    },
    enquiries: enquiries.slice(0, 100),
    customers: customers.slice(0, 100).map(function(user) {
      return {
        name: user.name,
        email: user.email,
        createdAt: user.createdAt,
        status: user.status
      };
    }),
    activity: activity.slice(0, 100),
    settings: settings
  };
}

function recordVisit(data) {
  data = data || {};
  const page = clean_(data.page || '/', 250);
  sheet_('Visits').appendRow([id_(), page, iso_()]);
  return { ok: true };
}

function changeAdminPassword(data) {
  data = data || {};
  const admin = auth_(data.token);
  if (!admin.ok) return admin;

  const currentPassword = String(data.currentPassword || '');
  const newPassword = String(data.newPassword || '');
  if (newPassword.length < 12) {
    return { ok: false, message: 'Use at least 12 characters for the new password.' };
  }
  if (newPassword === currentPassword) {
    return { ok: false, message: 'Choose a different password from your current one.' };
  }

  const sh = sheet_('Admins');
  if (sh.getLastRow() < 2) {
    return { ok: false, message: 'Administrator password is not initialized. Run setupSystem().' };
  }
  const saved = sh.getRange(2, 1, 1, 2).getValues()[0];
  if (hash_(currentPassword, saved[1]) !== saved[0]) {
    return { ok: false, message: 'Current password is incorrect.' };
  }

  const salt = id_();
  sh.getRange(2, 1, 1, 3).setValues([[hash_(newPassword, salt), salt, new Date()]]);
  log_('admin_password_changed', 'Password-only administrator password changed.');
  return { ok: true, message: 'Administrator password changed successfully.' };
}
