/** Sreenija Embroidery Works | Bind this project to a Google Spreadsheet.
 * Configure ADMIN_PIN in Script Properties before deployment.
 */
const TABLES = ['Items', 'Orders', 'Categories', 'Catalogs', 'Settings', 'Styles'];
const CARD_SIZES = ['small', 'medium', 'big'];
const MAX_MEDIA_BYTES = 15 * 1048576;
const MAX_PHOTO_BYTES = 5 * 1048576;

function doGet() {
  return HtmlService
    .createHtmlOutputFromFile('Index')
    .setTitle('Sreenija Embroidery Works')
    .addMetaTag('viewport', 'width=device-width,initial-scale=1,viewport-fit=cover');
}

function sheet_(name) {
  if (!TABLES.includes(name)) throw Error('Invalid table');
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw Error('Bind script to a Google Spreadsheet');
  let s = ss.getSheetByName(name);
  if (!s) {
    s = ss.insertSheet(name);
    s.appendRow(['id', 'json']);
  }
  return s;
}

function all_(name) {
  const s = sheet_(name);
  const n = s.getLastRow();
  if (n < 2) return [];
  return s.getRange(2, 1, n - 1, 2).getValues().map(r => {
    try {
      return JSON.parse(r[1]);
    } catch (e) {
      console.error('Invalid JSON ' + name + '/' + r[0]);
      return null;
    }
  }).filter(Boolean);
}

function folder_(key, name, parent) {
  const p = PropertiesService.getScriptProperties();
  const id = p.getProperty(key);
  if (id) {
    try {
      return DriveApp.getFolderById(id);
    } catch (e) {
      console.warn('Recreating missing folder ' + key);
    }
  }
  const f = parent ? parent.createFolder(name) : DriveApp.createFolder(name);
  p.setProperty(key, f.getId());
  return f;
}

function mirrorFolder_(name) {
  return folder_(
    'JSON_TABLE_FOLDER_' + name.toUpperCase(),
    name,
    folder_('ALL_JSON_FOLDER_ID', 'Sreenija Embroidery - All JSON Data')
  );
}

function mirror_(name, id, obj) {
  const folder = mirrorFolder_(name);
  const filename = encodeURIComponent(String(id)) + '.json';
  const files = folder.getFilesByName(filename);
  const text = JSON.stringify(obj, null, 2);
  if (files.hasNext()) {
    files.next().setContent(text);
  } else {
    folder.createFile(Utilities.newBlob(text, 'application/json', filename));
  }
}

function unmirror_(name, id) {
  if (!PropertiesService.getScriptProperties().getProperty('JSON_TABLE_FOLDER_' + name.toUpperCase())) return;
  const files = mirrorFolder_(name).getFilesByName(encodeURIComponent(String(id)) + '.json');
  while (files.hasNext()) files.next().setTrashed(true);
}

function withLock_(ms, fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(ms);
  try {
    return fn();
  } finally {
    lock.releaseLock();
  }
}

function put_(name, id, obj) {
  const key = String(id);
  return withLock_(10000, () => {
    const s = sheet_(name);
    const last = s.getLastRow();
    const ids = last > 1 ? s.getRange(2, 1, last - 1, 1).getValues() : [];
    const idx = ids.findIndex(r => String(r[0]) === key);
    const row = idx < 0 ? last + 1 : idx + 2;
    s.getRange(row, 1, 1, 2).setValues([[key, JSON.stringify(obj)]]);
    try {
      mirror_(name, key, obj);
    } catch (e) {
      console.error('Mirror failed: ' + e);
    }
    return obj;
  });
}

function del_(name, id) {
  const key = String(id);
  return withLock_(10000, () => {
    const s = sheet_(name);
    const last = s.getLastRow();
    if (last > 1) {
      const ids = s.getRange(2, 1, last - 1, 1).getValues();
      for (let i = ids.length - 1; i >= 0; i--) {
        if (String(ids[i][0]) === key) s.deleteRow(i + 2);
      }
    }
    try {
      unmirror_(name, key);
    } catch (e) {
      console.error(e);
    }
    return { ok: true };
  });
}

function pin_() {
  const p = PropertiesService.getScriptProperties().getProperty('ADMIN_PIN');
  if (!p) throw Error('Set ADMIN_PIN in Script Properties');
  return p;
}

function pinEq_(v) {
  const expected = pin_();
  const actual = String(v || '');
  if (!actual || actual.length !== expected.length) return false;
  let diff = 0;
  for (let i = 0; i < expected.length; i++) {
    diff |= expected.charCodeAt(i) ^ actual.charCodeAt(i);
  }
  return diff === 0;
}

function auth_(v) {
  if (!pinEq_(v)) throw Error('Invalid admin PIN');
}

function apiVerifyPin(v) {
  return { valid: pinEq_(v) };
}

function apiChangePin(v, next) {
  auth_(v);
  const candidate = String(next || '');
  if (!/^[A-Za-z0-9!@#$%^&*()_+\-=.?]{6,32}$/.test(candidate)) {
    throw Error('PIN must be 6-32 supported characters');
  }
  PropertiesService.getScriptProperties().setProperty('ADMIN_PIN', candidate);
  return { ok: true };
}

function defaults_(s) {
  return {
    id: 'main',
    brandTitle: 'Sreenija Embroidery Works',
    footerText: 'Sreenija Embroidery Works',
    whatsappNumber: '',
    instagram: '',
    backupRetention: 30,
    ...(s || {}),
    id: 'main'
  };
}

function apiBootstrap(v) {
  const admin = pinEq_(v);
  const visible = n => all_(n).filter(x => admin || x.active !== false);
  return {
    ok: true,
    data: {
      items: visible('Items'),
      orders: admin ? all_('Orders') : [],
      categories: visible('Categories'),
      catalogs: visible('Catalogs'),
      styles: all_('Styles'),
      settings: defaults_(all_('Settings').find(x => x.id === 'main'))
    }
  };
}

function apiSaveItem(v, x) {
  auth_(v);
  if (!x || !x.id || !String(x.title || '').trim() || !['gallery', 'product'].includes(x.type)) {
    throw Error('Invalid item');
  }
  x.price = Number(x.price);
  if (!Number.isFinite(x.price) || x.price < 0) throw Error('Invalid price');
  if (!Array.isArray(x.media) || x.media.some(m => !m || !/^https:\/\//i.test(m.src || ''))) {
    throw Error('Media must use HTTPS URLs');
  }
  x.cardSize = CARD_SIZES.includes(x.cardSize) ? x.cardSize : 'medium';
  put_('Items', x.id, x);
  return { ok: true };
}

function apiDeleteItem(v, id) {
  auth_(v);
  if (!id) throw Error('Invalid item ID');
  return del_('Items', id);
}

function apiSaveCategory(v, x) {
  auth_(v);
  if (!x || !x.id || !String(x.name || '').trim()) throw Error('Invalid category');
  put_('Categories', x.id, x);
  return { ok: true };
}

function apiDeleteCategory(v, id) {
  auth_(v);
  if (!id) throw Error('Invalid category ID');
  return del_('Categories', id);
}

function apiSaveCatalog(v, x) {
  auth_(v);
  if (!x || !x.id || !String(x.name || '').trim()) throw Error('Invalid catalog');
  put_('Catalogs', x.id, x);
  return { ok: true };
}

function apiDeleteCatalog(v, id) {
  auth_(v);
  if (!id) throw Error('Invalid catalog ID');
  return del_('Catalogs', id);
}

function apiSaveStyle(v, x) {
  auth_(v);
  if (!x || !String(x.Category || '').trim()) throw Error('Category required');
  put_('Styles', String(x.Category), x);
  return { ok: true };
}

function apiDeleteStyle(v, id) {
  auth_(v);
  if (!id) throw Error('Invalid style ID');
  return del_('Styles', id);
}

function apiSaveSettings(v, s) {
  auth_(v);
  const d = defaults_(s);
  d.backupRetention = Math.max(1, Math.min(365, Math.floor(Number(d.backupRetention) || 30)));
  put_('Settings', 'main', d);
  return { ok: true };
}

function apiUploadMedia(v, x) {
  auth_(v);
  const m = String(x && x.dataUrl || '').match(
    /^data:(image\/(?:jpeg|png|webp|gif)|video\/(?:mp4|webm|quicktime));base64,([A-Za-z0-9+/=]+)$/
  );
  if (!m || m[2].length > Math.ceil(MAX_MEDIA_BYTES * 4 / 3) + 16) {
    throw Error('Unsupported file or over 15 MB');
  }
  const bytes = Utilities.base64Decode(m[2]);
  if (bytes.length > MAX_MEDIA_BYTES) throw Error('Maximum 15 MB');
  const safeName = String(x.name || 'media').replace(/[^a-zA-Z0-9._-]/g, '_');
  const f = folder_('MEDIA_FOLDER_ID', 'Sreenija Embroidery Media').createFile(
    Utilities.newBlob(bytes, m[1], safeName)
  );
  f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  const id = encodeURIComponent(f.getId());
  const video = m[1].startsWith('video/');
  return {
    ok: true,
    media: {
      type: video ? 'video' : 'image',
      src: video
        ? 'https://drive.google.com/file/d/' + id + '/preview'
        : 'https://drive.google.com/thumbnail?id=' + id + '&sz=w1600',
      fileId: f.getId()
    }
  };
}

function reference_(p) {
  if (!p || !p.data) return '';
  if (!/^image\/(jpeg|png|webp)$/.test(String(p.mime))) {
    throw Error('Reference photo must be JPEG, PNG or WebP');
  }
  const b = Utilities.base64Decode(String(p.data));
  if (b.length > MAX_PHOTO_BYTES) throw Error('Reference photo max 5 MB');
  const safeName = 'ref_' + Date.now() + '_' + String(p.name || 'photo').replace(/[^a-zA-Z0-9._-]/g, '_');
  const f = folder_('ORDER_PHOTOS_FOLDER_ID', 'Sreenija Order Reference Photos').createFile(
    Utilities.newBlob(b, p.mime, safeName)
  );
  f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return 'https://drive.google.com/thumbnail?id=' + encodeURIComponent(f.getId()) + '&sz=w1200';
}

function apiCreateOrder(input) {
  const phone = String(input && input.phone || '').trim();
  if (!/^\d{10}$/.test(phone)) throw Error('10-digit phone required');
  if (!Array.isArray(input.items) || !input.items.length || input.items.length > 40) {
    throw Error('Invalid items');
  }
  const photoUrl = reference_(input.photo);
  return withLock_(10000, () => {
    const catalog = all_('Items');
    let total = 0;
    const items = input.items.map(x => {
      const found = catalog.find(i => String(i.id) === String(x.id) && i.active !== false);
      const qty = Number(x.qty);
      if (!found || !Number.isInteger(qty) || qty < 1 || qty > 99) throw Error('Unavailable item');
      const price = Number(found.price);
      if (!Number.isFinite(price) || price < 0) throw Error('Invalid price');
      total += price * qty;
      return {
        id: found.id,
        title: found.title,
        category: found.category || '',
        image: (found.media || []).find(m => m.type === 'image')?.src || '',
        qty,
        price
      };
    });
    const order = {
      orderId: 'ORD-' + Date.now() + '-' + Math.floor(Math.random() * 1000000),
      createdAt: new Date().toISOString(),
      phone,
      notes: String(input.notes || '').slice(0, 2000),
      language: input.language === 'te' ? 'te' : 'en',
      referencePhoto: photoUrl,
      items,
      totalAmount: total,
      status: 'New'
    };
    put_('Orders', order.orderId, order);
    return { ok: true, order };
  });
}

function apiSaveOrder(v, x) {
  auth_(v);
  const status = String(x && x.status || '').trim();
  if (!x || !x.orderId || !status || status.length > 100 || /[\u0000-\u001f\u007f]/.test(status)) {
    throw Error('Invalid order/status');
  }
  return withLock_(10000, () => {
    const o = all_('Orders').find(i => i.orderId === x.orderId);
    if (!o) throw Error('Order not found');
    put_('Orders', o.orderId, { ...o, status });
    return { ok: true, status };
  });
}

function apiDeleteOrder(v, id) {
  auth_(v);
  if (!id) throw Error('Invalid order ID');
  return del_('Orders', id);
}

function apiFindOrdersByPhone(phone) {
  const normalized = String(phone || '').trim();
  if (!/^\d{10}$/.test(normalized)) throw Error('10-digit phone required');
  return {
    ok: true,
    orders: all_('Orders')
      .filter(o => o.phone === normalized)
      .map(o => ({ orderId: o.orderId, createdAt: o.createdAt, status: o.status }))
      .sort((a, b) => b.createdAt.localeCompare(a.createdAt))
      .slice(0, 30)
  };
}

function apiFindOrder(id, phone) {
  const orderId = String(id || '').trim();
  const normalizedPhone = String(phone || '').trim();
  if (!/^ORD-\d+-\d+$/.test(orderId) || !/^\d{10}$/.test(normalizedPhone)) {
    throw Error('Order ID and phone required');
  }
  const o = all_('Orders').find(x => x.orderId === orderId && x.phone === normalizedPhone);
  return o
    ? {
        ok: true,
        order: {
          orderId: o.orderId,
          createdAt: o.createdAt,
          status: o.status,
          items: o.items,
          totalAmount: o.totalAmount,
          referencePhoto: o.referencePhoto || ''
        }
      }
    : { ok: false, message: 'Order not found' };
}

function apiClearOrders(v, phrase) {
  auth_(v);
  if (phrase !== 'DELETE ALL ORDERS') throw Error('Confirmation required');
  return withLock_(15000, () => {
    const orders = all_('Orders');
    const s = sheet_('Orders');
    const last = s.getLastRow();
    if (last > 1) s.deleteRows(2, last - 1);
    orders.forEach(o => {
      try {
        unmirror_('Orders', o.orderId);
      } catch (e) {
        console.error(e);
      }
    });
    return { ok: true, deleted: orders.length };
  });
}

function apiTranslateTelugu(texts) {
  if (!Array.isArray(texts) || texts.length > 60) throw Error('Too many texts');
  return texts.map(t => {
    try {
      return LanguageApp.translate(String(t || '').slice(0, 500), 'en', 'te');
    } catch (e) {
      return t;
    }
  });
}

function backupFolder_() {
  return folder_('BACKUP_FOLDER_ID', 'Sreenija Embroidery JSON Backups');
}

function createBackup_() {
  return withLock_(30000, () => {
    const now = new Date();
    const data = {
      app: 'Sreenija Embroidery Works',
      schemaVersion: 1,
      createdAt: now.toISOString(),
      tables: {},
      counts: {}
    };
    TABLES.forEach(n => {
      data.tables[n] = all_(n);
      data.counts[n] = data.tables[n].length;
    });
    const name = 'sreenija_backup_' +
      Utilities.formatDate(now, Session.getScriptTimeZone(), 'yyyyMMdd_HHmmss') + '_' +
      Utilities.getUuid().slice(0, 8) + '.json';
    const f = backupFolder_().createFile(Utilities.newBlob(JSON.stringify(data, null, 2), 'application/json', name));
    let removed = 0;
    try {
      removed = pruneBackups_();
    } catch (e) {
      console.error('Retention cleanup: ' + e);
    }
    return { ok: true, url: f.getUrl(), name: f.getName(), counts: data.counts, removed };
  });
}

function pruneBackups_() {
  const settings = defaults_(all_('Settings').find(x => x.id === 'main'));
  const days = Math.max(1, Math.min(365, Number(settings.backupRetention) || 30));
  const cutoff = Date.now() - days * 86400000;
  const files = backupFolder_().getFiles();
  let removed = 0;
  while (files.hasNext()) {
    const f = files.next();
    if (/^sreenija_backup_\d{8}_\d{6}(?:_[a-f0-9]{8})?\.json$/.test(f.getName()) && f.getDateCreated().getTime() < cutoff) {
      f.setTrashed(true);
      removed++;
    }
  }
  return removed;
}

function apiBackupToDrive(v) {
  auth_(v);
  try {
    const result = createBackup_();
    PropertiesService.getScriptProperties().deleteProperty('BACKUP_LAST_ERROR');
    return result;
  } catch (e) {
    backupFailureAlert_(e, 'manual backup');
    throw e;
  }
}

function backupFailureAlert_(error, source) {
  const props = PropertiesService.getScriptProperties();
  const message = String(error && error.stack || error).slice(0, 3500);
  const detail = { at: new Date().toISOString(), source: source || 'daily', message };
  props.setProperty('BACKUP_LAST_ERROR', JSON.stringify(detail));
  const recipient = props.getProperty('BACKUP_ALERT_EMAIL') || Session.getEffectiveUser().getEmail();
  if (!recipient) {
    console.error('Backup failed; set BACKUP_ALERT_EMAIL: ' + message);
    return;
  }
  try {
    MailApp.sendEmail({
      to: recipient,
      subject: 'Sreenija Embroidery: Google Drive backup failed',
      body: 'Backup source: ' + detail.source +
        '\nTime: ' + detail.at +
        '\n\nError: ' + message +
        '\n\nCheck Apps Script executions and Drive permissions.'
    });
  } catch (mailError) {
    console.error('Backup alert email failed: ' + mailError);
  }
}

function dailyJsonBackup_() {
  try {
    const result = createBackup_();
    PropertiesService.getScriptProperties().deleteProperty('BACKUP_LAST_ERROR');
    return result;
  } catch (e) {
    backupFailureAlert_(e, 'scheduled daily backup');
    throw e;
  }
}

function apiEnableDailyBackup(v) {
  auth_(v);
  apiDisableDailyBackup(v);
  ScriptApp.newTrigger('dailyJsonBackup_').timeBased().everyDays(1).atHour(2).create();
  return { ok: true };
}

function apiDisableDailyBackup(v) {
  auth_(v);
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'dailyJsonBackup_')
    .forEach(t => ScriptApp.deleteTrigger(t));
  return { ok: true };
}

function recordKey_(table, obj) {
  if (table === 'Orders') return obj.orderId;
  if (table === 'Styles') return obj.Category;
  return obj.id;
}

function apiSyncAllJson(v) {
  auth_(v);
  const counts = {};
  TABLES.forEach(n => {
    const rows = all_(n);
    rows.forEach(o => mirror_(n, recordKey_(n, o), o));
    counts[n] = rows.length;
  });
  return {
    ok: true,
    counts,
    folderUrl: folder_('ALL_JSON_FOLDER_ID', 'Sreenija Embroidery - All JSON Data').getUrl()
  };
}

function apiBackupStatus(v) {
  auth_(v);
  const folder = backupFolder_();
  const files = folder.getFiles();
  const list = [];
  while (files.hasNext()) {
    const f = files.next();
    if (/^sreenija_backup_/.test(f.getName())) {
      list.push({ name: f.getName(), url: f.getUrl(), createdAt: f.getDateCreated().toISOString() });
    }
  }
  list.sort((a, b) => b.createdAt.localeCompare(a.createdAt));
  const settings = defaults_(all_('Settings').find(x => x.id === 'main'));
  let lastError = null;
  try {
    lastError = JSON.parse(PropertiesService.getScriptProperties().getProperty('BACKUP_LAST_ERROR') || 'null');
  } catch (e) {
    lastError = null;
  }
  return {
    ok: true,
    folderUrl: folder.getUrl(),
    retentionDays: Math.max(1, Math.min(365, Number(settings.backupRetention) || 30)),
    lastError,
    alertEmailConfigured: !!PropertiesService.getScriptProperties().getProperty('BACKUP_ALERT_EMAIL'),
    dailyEnabled: ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === 'dailyJsonBackup_'),
    latest: list.slice(0, 10)
  };
}

function apiSetBackupAlertEmail(v, email) {
  auth_(v);
  const normalized = String(email || '').trim();
  if (normalized && !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(normalized)) {
    throw Error('Enter a valid alert email');
  }
  const props = PropertiesService.getScriptProperties();
  if (normalized) props.setProperty('BACKUP_ALERT_EMAIL', normalized);
  else props.deleteProperty('BACKUP_ALERT_EMAIL');
  return { ok: true, configured: !!normalized };
}
