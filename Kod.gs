// ============================================================================
// Chillworks - Teknik Arşiv & Kıyaslama Portalı — Google Apps Script (Kod.gs)
// ============================================================================
// Deploy: Dağıt > Yeni Dağıtım > Web Uygulaması
//   - Şu olarak yürüt: Ben
//   - Erişimi olanlar: Herkes
// ============================================================================

const SHEET_ID = '1EdWbxrSei9XcheqqPZjpT149zvFXi1JOqCG5rp7VJdA';
const ARCHIVE_SHEET_NAME = 'Arsiv';
const CHAT_SHEET_NAME = 'Chat_Mesajlar';
const USERS_SHEET_NAME = 'Uyeler';
const ROLES_SHEET_NAME = 'Ozel_Roller';
const CATALOG_SHEET_NAME = 'Katalog_Bellek';
const TOOLROOM_SHEET_NAME = 'Takimhane_Bildirimleri';
const INVENTORY_SHEET_NAME = 'Envanter_Raf';
const SUPPORT_SHEET_NAME = 'Destek_Talepleri';
const ADMIN_USERNAME = 'nicknamelgd';
const TZ = 'Europe/Istanbul';

// ----------------------------------------------------------------------------
// ORTAK YARDIMCILAR
// ----------------------------------------------------------------------------
function getSpreadsheet() {
  try {
    const active = SpreadsheetApp.getActiveSpreadsheet();
    if (active) return active;
  } catch (err) {
    // Bağlı olmayan (standalone) dağıtımlarda SHEET_ID ile aç
  }
  return SpreadsheetApp.openById(SHEET_ID);
}

function getOrCreateSheet(name, headers) {
  const ss = getSpreadsheet();
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    if (headers && headers.length) {
      sheet.appendRow(headers);
    }
  } else if (sheet.getLastRow() === 0 && headers && headers.length) {
    sheet.appendRow(headers);
  }
  return sheet;
}

function jsonOut(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function formatNowTr() {
  return Utilities.formatDate(new Date(), TZ, 'dd.MM.yyyy HH:mm:ss');
}

function parseJsonSafe(raw) {
  try {
    return JSON.parse(String(raw || ''));
  } catch (err) {
    return null;
  }
}

function isSuperAdminName(username) {
  return String(username || '').trim().replace(/^@+/, '').toLowerCase() === ADMIN_USERNAME.toLowerCase();
}

function canManageName(username) {
  if (isSuperAdminName(username)) return true;
  const u = findUserRow(username);
  if (!u) return false;
  const role = String(u.role || '').trim().toLowerCase();
  return role === 'yetkili' || role === 'super admin';
}

// ----------------------------------------------------------------------------
// 1) CHAT / MESAJLAR (Chat_Mesajlar)
// ----------------------------------------------------------------------------
function getChatSheet() {
  return getOrCreateSheet(CHAT_SHEET_NAME, ['ID', 'Gonderen', 'Rol', 'Mesaj', 'Zaman']);
}

function readChatMessages(limit) {
  const maxItems = limit || 100;
  const sheet = getChatSheet();
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return [];

  const startRow = Math.max(2, lastRow - maxItems + 1);
  const numRows = lastRow - startRow + 1;
  const values = sheet.getRange(startRow, 1, numRows, 5).getValues();

  const out = [];
  for (let i = 0; i < values.length; i++) {
    const r = values[i];
    const msgText = String(r[3] || '').trim();
    if (!msgText) continue;
    const rawTime = r[4];
    const timestamp = rawTime instanceof Date
      ? rawTime.toISOString()
      : String(rawTime || '');
    out.push({
      id: String(r[0] || ('msg-' + (startRow + i))),
      sender: String(r[1] || 'kullanici').trim(),
      role: String(r[2] || 'Üye').trim(),
      text: msgText,
      timestamp: timestamp,
    });
  }
  return out;
}

function handleGetChat() {
  return jsonOut({
    ok: true,
    success: true,
    messages: readChatMessages(100),
  });
}

function handleSendChat(body) {
  const text = String((body && (body.text || body.message || body.mesaj)) || '').trim();
  if (!text) {
    return jsonOut({ ok: false, success: false, error: 'Mesaj metni boş olamaz.' });
  }
  const sheet = getChatSheet();
  const id = String((body && body.id) || ('msg-' + Date.now() + '-' + Math.floor(Math.random() * 10000)));
  const sender = String((body && (body.sender || body.username || body.gonderen)) || 'kullanici')
    .trim()
    .replace(/^@+/, '') || 'kullanici';
  const role = String((body && (body.role || body.rol)) || 'Üye').trim();
  const zaman = formatNowTr();

  sheet.appendRow([id, sender, role, text, zaman]);

  return jsonOut({
    ok: true,
    success: true,
    message: {
      id: id,
      sender: sender,
      role: role,
      text: text,
      timestamp: zaman,
    },
  });
}

// ----------------------------------------------------------------------------
// 2) KULLANICI / YETKİ YÖNETİMİ (Uyeler)
// ----------------------------------------------------------------------------
function getUsersSheet() {
  return getOrCreateSheet(USERS_SHEET_NAME, [
    'KullaniciAdi',
    'Sifre',
    'EPosta',
    'EPostaOnayli',
    'Rol',
    'Durum',
    'DogrulamaKodu',
    'OlusturmaTarihi',
  ]);
}

function findUserRow(username) {
  const key = String(username || '').trim().replace(/^@+/, '').toLowerCase();
  if (!key) return null;
  const sheet = getUsersSheet();
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return null;

  const values = sheet.getRange(2, 1, lastRow - 1, 8).getValues();
  for (let i = 0; i < values.length; i++) {
    const r = values[i];
    const u = String(r[0] || '').trim().replace(/^@+/, '').toLowerCase();
    if (u === key) {
      return {
        rowIndex: i + 2,
        username: String(r[0] || '').trim(),
        password: String(r[1] || ''),
        email: String(r[2] || '').trim(),
        emailVerified: r[3] === true || String(r[3]).toLowerCase() === 'true',
        role: isSuperAdminName(r[0]) ? 'Super Admin' : String(r[4] || 'Operatör').trim(),
        status: String(r[5] || 'active').trim(),
        verifyCode: String(r[6] || '').trim(),
        createdAt: r[7] instanceof Date ? r[7].toISOString() : String(r[7] || ''),
      };
    }
  }
  return null;
}

function listAllUsers() {
  const sheet = getUsersSheet();
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return [];
  const values = sheet.getRange(2, 1, lastRow - 1, 8).getValues();
  return values
    .filter(r => String(r[0] || '').trim() !== '')
    .map(r => ({
      username: String(r[0] || '').trim(),
      email: String(r[2] || '').trim(),
      emailVerified: r[3] === true || String(r[3]).toLowerCase() === 'true',
      role: isSuperAdminName(r[0]) ? 'Super Admin' : String(r[4] || 'Operatör').trim(),
      status: String(r[5] || 'active').trim(),
      createdAt: r[7] instanceof Date ? r[7].toISOString() : String(r[7] || ''),
    }));
}

function handleLogin(body) {
  const username = String(body.username || '').trim().replace(/^@+/, '');
  const password = String(body.password || '');
  const user = findUserRow(username);
  if (!user || user.password !== password) {
    return jsonOut({ ok: false, success: false, message: 'Kullanıcı adı veya şifre hatalı.' });
  }
  if (/suspend|aski/i.test(user.status) && !isSuperAdminName(username)) {
    return jsonOut({ ok: false, success: false, message: 'Hesabınız askıya alınmıştır.' });
  }
  return jsonOut({
    ok: true,
    success: true,
    message: 'Giriş başarılı!',
    username: user.username,
    email: user.email,
    emailVerified: user.emailVerified,
    role: user.role,
    status: user.status,
    roles: readCustomRoles(),
  });
}

function handleRegister(body) {
  const username = String(body.username || '').trim().replace(/^@+/, '');
  const password = String(body.password || '');
  if (username.length < 2 || password.length < 4) {
    return jsonOut({ ok: false, success: false, message: 'Geçerli kullanıcı adı ve en az 4 karakterli şifre girin.' });
  }
  if (findUserRow(username)) {
    return jsonOut({ ok: false, success: false, message: 'Bu kullanıcı adı zaten alınmış.' });
  }
  const role = isSuperAdminName(username) ? 'Super Admin' : 'Operatör';
  const sheet = getUsersSheet();
  sheet.appendRow([username, password, '', false, role, 'active', '', formatNowTr()]);
  return jsonOut({
    ok: true,
    success: true,
    message: 'Kayıt başarılı!',
    username: username,
    email: '',
    emailVerified: false,
    role: role,
    status: 'active',
    roles: readCustomRoles(),
  });
}

function handleGetProfile(body) {
  const user = findUserRow(body.username);
  if (!user) return jsonOut({ ok: false, success: false, message: 'Kullanıcı bulunamadı.' });
  return jsonOut({
    ok: true,
    success: true,
    user: {
      username: user.username,
      email: user.email,
      emailVerified: user.emailVerified,
      role: user.role,
      status: user.status,
    },
    roles: readCustomRoles(),
  });
}

function handleSendVerification(body) {
  const user = findUserRow(body.username);
  const email = String(body.email || '').trim();
  if (!user) return jsonOut({ ok: false, success: false, message: 'Kullanıcı bulunamadı.' });
  if (!email || email.indexOf('@') === -1) {
    return jsonOut({ ok: false, success: false, message: 'Geçerli bir e-posta adresi girin.' });
  }
  const code = String(Math.floor(100000 + Math.random() * 900000));
  const sheet = getUsersSheet();
  sheet.getRange(user.rowIndex, 3).setValue(email);
  sheet.getRange(user.rowIndex, 4).setValue(false);
  sheet.getRange(user.rowIndex, 7).setValue(code);
  try {
    MailApp.sendEmail({
      to: email,
      subject: 'Chillworks Portal - E-Posta Doğrulama Kodu',
      body: 'Merhaba @' + user.username + ',\n\n6 haneli doğrulama kodunuz: ' + code + '\n\nChillworks Teknik Arşiv Portalı',
    });
  } catch (err) {
    return jsonOut({ ok: false, success: false, message: 'E-posta gönderilemedi: ' + err.message });
  }
  return jsonOut({ ok: true, success: true, message: '6 haneli doğrulama kodu e-posta adresinize gönderildi.' });
}

function handleVerifyCode(body) {
  const user = findUserRow(body.username);
  const code = String(body.code || '').replace(/\D/g, '').trim();
  if (!user) return jsonOut({ ok: false, success: false, message: 'Kullanıcı bulunamadı.' });
  if (!code || user.verifyCode !== code) {
    return jsonOut({ ok: false, success: false, message: 'Doğrulama kodu geçersiz.' });
  }
  const sheet = getUsersSheet();
  sheet.getRange(user.rowIndex, 4).setValue(true);
  sheet.getRange(user.rowIndex, 7).setValue('');
  return jsonOut({ ok: true, success: true, message: 'E-posta adresiniz başarıyla onaylandı!' });
}

function handleChangePassword(body) {
  const user = findUserRow(body.username);
  if (!user) return jsonOut({ ok: false, success: false, message: 'Kullanıcı bulunamadı.' });
  if (String(body.currentPassword || '') !== user.password) {
    return jsonOut({ ok: false, success: false, message: 'Mevcut şifre hatalı.' });
  }
  const newPass = String(body.newPassword || '');
  if (newPass.length < 4) {
    return jsonOut({ ok: false, success: false, message: 'Yeni şifre en az 4 karakter olmalıdır.' });
  }
  getUsersSheet().getRange(user.rowIndex, 2).setValue(newPass);
  return jsonOut({ ok: true, success: true, message: 'Şifreniz başarıyla güncellendi.' });
}

function handleAdminUserAction(body) {
  const actor = String(body.adminUser || body.username || '').trim();
  if (!canManageName(actor)) {
    return jsonOut({ ok: false, success: false, message: 'Yetkisiz işlem.' });
  }
  const targetName = String(body.targetUser || body.targetUsername || '').trim().replace(/^@+/, '');
  if (!targetName || isSuperAdminName(targetName)) {
    return jsonOut({ ok: false, success: false, message: 'Super Admin hesabı korumalıdır.' });
  }
  const user = findUserRow(targetName);
  if (!user) return jsonOut({ ok: false, success: false, message: 'Hedef kullanıcı bulunamadı.' });

  const sheet = getUsersSheet();
  const sub = String(body.subAction || body.action || '').toLowerCase();

  if (sub === 'delete') {
    sheet.deleteRow(user.rowIndex);
    return jsonOut({ ok: true, success: true, message: '@' + targetName + ' silindi.' });
  }
  if (sub === 'approve') {
    sheet.getRange(user.rowIndex, 6).setValue('active');
    if (body.role && body.role !== 'Super Admin') {
      sheet.getRange(user.rowIndex, 5).setValue(String(body.role));
    }
    return jsonOut({ ok: true, success: true, message: '@' + targetName + ' onaylandı.' });
  }
  if (sub === 'suspend') {
    sheet.getRange(user.rowIndex, 6).setValue('suspended');
    return jsonOut({ ok: true, success: true, message: '@' + targetName + ' askıya alındı.' });
  }
  if (sub === 'set_role' || sub === 'update_role' || sub === 'admin_set_role') {
    const newRole = String(body.role || body.newRole || body.rol || '').trim();
    if (!newRole || newRole === 'Super Admin') {
      return jsonOut({ ok: false, success: false, message: 'Geçersiz rol.' });
    }
    sheet.getRange(user.rowIndex, 5).setValue(newRole);
    return jsonOut({ ok: true, success: true, message: '@' + targetName + ' rolü "' + newRole + '" olarak güncellendi.' });
  }
  return jsonOut({ ok: false, success: false, message: 'Bilinmeyen yönetici işlemi: ' + sub });
}

// ----------------------------------------------------------------------------
// 3) ÖZEL ROLLER (Ozel_Roller)
// ----------------------------------------------------------------------------
function readCustomRoles() {
  const sheet = getOrCreateSheet(ROLES_SHEET_NAME, ['RolesJSON', 'Guncelleme']);
  if (sheet.getLastRow() <= 1) return [];
  const raw = sheet.getRange(2, 1).getValue();
  const parsed = parseJsonSafe(raw);
  return Array.isArray(parsed) ? parsed : [];
}

function handleSaveCustomRoles(body) {
  if (!canManageName(body.username)) {
    return jsonOut({ ok: false, success: false, message: 'Yetkisiz işlem.' });
  }
  const roles = Array.isArray(body.roles) ? body.roles : [];
  const sheet = getOrCreateSheet(ROLES_SHEET_NAME, ['RolesJSON', 'Guncelleme']);
  sheet.getRange(2, 1, 1, 2).setValues([[JSON.stringify(roles), formatNowTr()]]);
  return jsonOut({ ok: true, success: true, message: 'Roller kaydedildi.', roles: roles });
}

// ----------------------------------------------------------------------------
// 4) ORTAK KATALOG BELLEĞİ (Katalog_Bellek)
// ----------------------------------------------------------------------------
function readCatalogCache() {
  const sheet = getOrCreateSheet(CATALOG_SHEET_NAME, ['Sorgu', 'Kategori', 'SonuclarJSON', 'Tarih']);
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return [];
  const values = sheet.getRange(2, 1, lastRow - 1, 4).getValues();
  return values
    .filter(r => String(r[0] || '').trim() !== '')
    .map(r => ({
      sorgu: String(r[0] || ''),
      kategori: String(r[1] || 'Tümü'),
      sonuclar: parseJsonSafe(r[2]) || [],
      tarih: r[3] instanceof Date ? r[3].toISOString() : String(r[3] || ''),
    }));
}

function handleSaveCatalogCache(body) {
  const sorgu = String(body.sorgu || '').trim();
  const kategori = String(body.kategori || 'Tümü').trim();
  const sonuclar = Array.isArray(body.sonuclar) ? body.sonuclar : [];
  if (!sorgu || !sonuclar.length) {
    return jsonOut({ ok: false, success: false, message: 'Eksik katalog kaydı.' });
  }
  const sheet = getOrCreateSheet(CATALOG_SHEET_NAME, ['Sorgu', 'Kategori', 'SonuclarJSON', 'Tarih']);
  sheet.appendRow([sorgu, kategori, JSON.stringify(sonuclar), formatNowTr()]);
  return jsonOut({ ok: true, success: true, message: 'Katalog belleğe kaydedildi.' });
}

// ----------------------------------------------------------------------------
// 5) TAKIMHANE BİLDİRİMLERİ (Takimhane_Bildirimleri)
// ----------------------------------------------------------------------------
function readToolroomAlerts() {
  const sheet = getOrCreateSheet(TOOLROOM_SHEET_NAME, [
    'ID',
    'Gonderen',
    'TezgahParca',
    'ParcaAdi',
    'Malzeme',
    'Durum',
    'Tarih',
    'Guncelleyen',
    'TakimlarJSON',
  ]);
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return [];
  const values = sheet.getRange(2, 1, lastRow - 1, 9).getValues();
  return values
    .filter(r => String(r[0] || '').trim() !== '')
    .map(r => ({
      id: String(r[0] || ''),
      gonderen: String(r[1] || ''),
      tezgahParca: String(r[2] || ''),
      parcaAdi: String(r[3] || ''),
      malzeme: String(r[4] || ''),
      durum: String(r[5] || 'Bekliyor'),
      tarih: r[6] instanceof Date ? r[6].toISOString() : String(r[6] || ''),
      guncelleyen: String(r[7] || ''),
      takimlar: parseJsonSafe(r[8]) || [],
    }))
    .reverse();
}

function handleSendToolroomAlert(body) {
  const sheet = getOrCreateSheet(TOOLROOM_SHEET_NAME, [
    'ID',
    'Gonderen',
    'TezgahParca',
    'ParcaAdi',
    'Malzeme',
    'Durum',
    'Tarih',
    'Guncelleyen',
    'TakimlarJSON',
  ]);
  const id = String(body.id || ('TR-' + Date.now()));
  const takimlar = Array.isArray(body.takimlar) ? body.takimlar : [];
  sheet.appendRow([
    id,
    String(body.gonderen || 'operatör'),
    String(body.tezgahParca || ''),
    String(body.parcaAdi || ''),
    String(body.malzeme || ''),
    String(body.durum || 'Bekliyor'),
    String(body.tarih || formatNowTr()),
    '',
    JSON.stringify(takimlar),
  ]);
  return jsonOut({ ok: true, success: true, id: id, message: 'Takımhane bildirimi kaydedildi.' });
}

function handleUpdateToolroomAlert(body) {
  const id = String(body.id || body.alertId || '').trim();
  const nextStatus = String(body.durum || body.status || 'Bekliyor').trim();
  const updater = String(body.guncelleyen || body.username || '').trim();
  const sheet = getOrCreateSheet(TOOLROOM_SHEET_NAME, [
    'ID',
    'Gonderen',
    'TezgahParca',
    'ParcaAdi',
    'Malzeme',
    'Durum',
    'Tarih',
    'Guncelleyen',
    'TakimlarJSON',
  ]);
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return jsonOut({ ok: false, success: false, message: 'Talep bulunamadı.' });
  const ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) {
    if (String(ids[i][0] || '').trim() === id) {
      sheet.getRange(i + 2, 6).setValue(nextStatus);
      sheet.getRange(i + 2, 8).setValue(updater);
      return jsonOut({ ok: true, success: true, message: 'Durum güncellendi.' });
    }
  }
  return jsonOut({ ok: false, success: false, message: 'Talep ID bulunamadı.' });
}

// ----------------------------------------------------------------------------
// 6) ENVANTER / RAF (Envanter_Raf)
// ----------------------------------------------------------------------------
function readInventory() {
  const sheet = getOrCreateSheet(INVENTORY_SHEET_NAME, ['ItemsJSON', 'Guncelleme']);
  if (sheet.getLastRow() <= 1) return [];
  const raw = sheet.getRange(2, 1).getValue();
  const parsed = parseJsonSafe(raw);
  return Array.isArray(parsed) ? parsed : [];
}

function handleSaveInventory(body) {
  const items = Array.isArray(body.items) ? body.items : [];
  const sheet = getOrCreateSheet(INVENTORY_SHEET_NAME, ['ItemsJSON', 'Guncelleme']);
  sheet.getRange(2, 1, 1, 2).setValues([[JSON.stringify(items), formatNowTr()]]);
  return jsonOut({ ok: true, success: true, message: 'Envanter kaydedildi.' });
}

// ----------------------------------------------------------------------------
// 7) DESTEK TALEPLERİ (Destek_Talepleri)
// ----------------------------------------------------------------------------
function readSupportTickets() {
  const sheet = getOrCreateSheet(SUPPORT_SHEET_NAME, ['Kullanici', 'Konu', 'Mesaj', 'Tarih', 'Durum']);
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return [];
  const values = sheet.getRange(2, 1, lastRow - 1, 5).getValues();
  return values
    .filter(r => String(r[1] || r[2] || '').trim() !== '')
    .map(r => ({
      username: String(r[0] || 'misafir'),
      subject: String(r[1] || ''),
      message: String(r[2] || ''),
      date: r[3] instanceof Date ? r[3].toISOString() : String(r[3] || ''),
      status: String(r[4] || 'Yeni'),
    }))
    .reverse();
}

function handleSupportTicket(body) {
  const sheet = getOrCreateSheet(SUPPORT_SHEET_NAME, ['Kullanici', 'Konu', 'Mesaj', 'Tarih', 'Durum']);
  sheet.appendRow([
    String(body.username || 'misafir'),
    String(body.subject || 'Destek Talebi'),
    String(body.message || ''),
    formatNowTr(),
    'Yeni',
  ]);
  return jsonOut({ ok: true, success: true, message: 'Destek mesajınız kaydedildi.' });
}

// ----------------------------------------------------------------------------
// 8) ARŞİV OKUMA (Arsiv)
// ----------------------------------------------------------------------------
function readArchiveRecords() {
  const ss = getSpreadsheet();
  const sheet = ss.getSheetByName(ARCHIVE_SHEET_NAME);
  if (!sheet || sheet.getLastRow() <= 1) return [];
  const values = sheet.getDataRange().getValues();
  const headers = values[0].map(h => String(h || '').trim());
  const rows = [];
  for (let i = 1; i < values.length; i++) {
    const obj = {};
    for (let j = 0; j < headers.length; j++) {
      const val = values[i][j];
      obj[headers[j] || ('col_' + j)] = val instanceof Date ? val.toISOString() : val;
    }
    rows.push(obj);
  }
  return rows;
}

// ----------------------------------------------------------------------------
// HTTP ROUTING: doGet & doPost
// ----------------------------------------------------------------------------
function doGet(e) {
  try {
    const action = (e && e.parameter && e.parameter.action) ? String(e.parameter.action).trim() : '';

    if (action === 'getChat') {
      return handleGetChat();
    }

    return jsonOut({
      ok: true,
      success: true,
      records: readArchiveRecords(),
      customRoles: readCustomRoles(),
      katalogBellek: readCatalogCache(),
      toolroomAlerts: readToolroomAlerts(),
      inventory: readInventory(),
      chatMessages: readChatMessages(100),
    });
  } catch (err) {
    return jsonOut({ ok: false, success: false, error: err && err.message ? err.message : String(err) });
  }
}

function doPost(e) {
  try {
    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    const body = parseJsonSafe(raw) || {};
    const action = String(body.action || '').trim();

    if (action === 'sendChat') return handleSendChat(body);
    if (action === 'login') return handleLogin(body);
    if (action === 'register') return handleRegister(body);
    if (action === 'get_profile') return handleGetProfile(body);
    if (action === 'send_verification') return handleSendVerification(body);
    if (action === 'verify_code') return handleVerifyCode(body);
    if (action === 'change_password') return handleChangePassword(body);
    if (action === 'support_ticket') return handleSupportTicket(body);
    if (action === 'saveCustomRoles') return handleSaveCustomRoles(body);
    if (action === 'saveCatalogCache') return handleSaveCatalogCache(body);
    if (action === 'sendToolroomAlert') return handleSendToolroomAlert(body);
    if (action === 'updateToolroomAlert') return handleUpdateToolroomAlert(body);
    if (action === 'saveInventory') return handleSaveInventory(body);
    if (action === 'admin_user_action' || action === 'admin_set_role') return handleAdminUserAction(body);
    if (action === 'admin_get_data') {
      if (!canManageName(body.adminUser || body.username)) {
        return jsonOut({ ok: false, success: false, message: 'Yetkisiz erişim.' });
      }
      return jsonOut({
        ok: true,
        success: true,
        users: listAllUsers(),
        roles: readCustomRoles(),
        tickets: readSupportTickets(),
      });
    }

    return jsonOut({ ok: false, success: false, error: 'Bilinmeyen action: ' + action });
  } catch (err) {
    return jsonOut({ ok: false, success: false, error: err && err.message ? err.message : String(err) });
  }
}
