const APP_CONFIG = {
  SPREADSHEET_PROPERTY: 'PET_AGENDAMENTO_V3_SPREADSHEET_ID',
  SECRET_PROPERTY: 'PET_AGENDAMENTO_V3_SECRET',
  SPREADSHEET_NAME: 'PET_Agendamento_2026_Login',
  USERS_SHEET: 'Usuarios',
  AVAILABILITY_SHEET: 'Disponibilidades',
  ADMINS_SHEET: 'Administradores',
  ADMIN_BOOTSTRAP_KEY_PROPERTY: 'PET_ADMIN_BOOTSTRAP_KEY',
  SESSION_HOURS: 12
};

const DEPARTMENTS = ['Marketing', 'Patrimônio', 'Documentação', 'Gestão Ágil', 'Orientador'];
const ADMIN_DEPARTMENTS = ['Gestão Ágil', 'Orientador'];

const DEFAULT_MEMBERS = [];

const DAYS = ['Segunda-feira', 'Terça-feira', 'Quarta-feira', 'Quinta-feira', 'Sexta-feira'];
const TIME_SLOTS = [
  '07:00 - 08:40', '08:40 - 10:20', '10:20 - 12:00',
  '12:00 - 13:40', '13:40 - 15:20', '15:20 - 17:00',
  '17:00 - 18:40', '18:40 - 20:20', '20:20 - 21:00'
];

function doGet() {
  return HtmlService
    .createTemplateFromFile('Index')
    .evaluate()
    .setTitle('PET - Disponibilidade 2026')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover');
}

function include(nomeArquivo) {
  return HtmlService.createHtmlOutputFromFile(nomeArquivo).getContent();
}

/**
 * Cria ou redefine o acesso de um integrante.
 * CPF/RG NÃO são armazenados em texto puro: somente hashes irreversíveis.
 */
function registerOrResetAccess(payload) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const input = validateRegistrationPayload_(payload);
    const suppliedAdminKey = String((payload && payload.adminKey) || '').trim().toUpperCase();
    const ss = getOrCreateSpreadsheet_();
    const sheet = ss.getSheetByName(APP_CONFIG.USERS_SHEET);
    const users = readUsers_(ss, true);

    const cpfHash = hashIdentity_('CPF|' + input.cpf);
    const rgHash = hashIdentity_('RG|' + input.rg);
    const normalizedName = normalizeName_(input.name);
    const wantsAdminRole = isAdminDepartment_(input.department);
    const alreadyAuthorizedByIdentity = isAuthorizedAdminIdentity_(ss, cpfHash, rgHash);
    const bootstrapKeyValid = wantsAdminRole && !alreadyAuthorizedByIdentity && suppliedAdminKey && isValidBootstrapKey_(suppliedAdminKey);
    if (wantsAdminRole && !alreadyAuthorizedByIdentity && suppliedAdminKey && !bootstrapKeyValid) {
      throw new Error('Chave administrativa inválida. Apague a chave para criar um acesso comum aguardando aprovação ou solicite a chave correta ao responsável.');
    }

    let user = users.find(u => u.cpfHash === cpfHash && u.rgHash === rgHash && u.active);
    if (!user) {
      const sameName = users.find(u => normalizeName_(u.name) === normalizedName && u.active);
      if (sameName && sameName.cpfHash && sameName.rgHash) {
        throw new Error('Este nome já possui cadastro com outros documentos. Procure um administrador para conferir o cadastro.');
      }
      if (sameName && !sameName.cpfHash && !sameName.rgHash) user = sameName;
    }

    const password = generatePassword_();
    const now = new Date();

    if (user) {
      const row = user.row;
      const passwordHash = hashPassword_(user.id, password);
      sheet.getRange(row, 2, 1, 10).setValues([[
        input.name,
        cpfHash,
        maskCpf_(input.cpf),
        rgHash,
        maskRg_(input.rg),
        input.department,
        passwordHash,
        user.createdAt || now,
        now,
        true
      ]]);
    } else {
      const id = Utilities.getUuid();
      const passwordHash = hashPassword_(id, password);
      sheet.appendRow([
        id,
        input.name,
        cpfHash,
        maskCpf_(input.cpf),
        rgHash,
        maskRg_(input.rg),
        input.department,
        passwordHash,
        now,
        now,
        true
      ]);
      ensureAvailabilityRow_(ss, id, input.name);
      user = { id: id };
    }

    SpreadsheetApp.flush();
    const refreshed = findUserById_(ss, user.id);
    ensureAvailabilityRow_(ss, refreshed.id, refreshed.name);

    // Segurança administrativa:
    // 1) escolher Gestão Ágil/Orientador NÃO concede privilégio automaticamente;
    // 2) quem já foi autorizado por CPF+RG mantém a autorização após redefinir a senha;
    // 3) a chave bootstrap é de uso único e serve apenas para criar/recuperar o primeiro administrador.
    if (wantsAdminRole) {
      if (alreadyAuthorizedByIdentity) {
        upsertAdminAuthorization_(ss, refreshed, 'REVALIDAÇÃO POR IDENTIDADE');
      } else if (bootstrapKeyValid) {
        upsertAdminAuthorization_(ss, refreshed, 'CHAVE BOOTSTRAP');
        consumeBootstrapKey_();
      }
    } else {
      revokeAdminAuthorization_(ss, refreshed.id, cpfHash, rgHash);
    }

    SpreadsheetApp.flush();
    const finalUser = findUserById_(ss, refreshed.id);
    const token = createSessionToken_(finalUser.id);

    return {
      password: password,
      token: token,
      session: buildSessionData_(ss, finalUser)
    };
  } finally {
    lock.releaseLock();
  }
}

function loginWithPassword(name, password) {
  const ss = getOrCreateSpreadsheet_();
  const normalizedName = normalizeName_(name);
  const pwd = String(password || '').trim().toUpperCase();
  if (!normalizedName || !pwd) throw new Error('Informe seu nome e a senha de acesso.');

  const users = readUsers_(ss, true).filter(u => u.active && normalizeName_(u.name) === normalizedName);
  const user = users.find(u => u.passwordHash && safeEquals_(u.passwordHash, hashPassword_(u.id, pwd)));
  if (!user) throw new Error('Nome ou senha incorretos. Se perdeu a senha, use “Gerar / redefinir acesso”.');

  const token = createSessionToken_(user.id);
  return { token: token, session: buildSessionData_(ss, user) };
}

function getSessionData(token) {
  const ss = getOrCreateSpreadsheet_();
  const user = requireSession_(ss, token, false);
  return buildSessionData_(ss, user);
}

function saveMyAvailability(token, availability) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = getOrCreateSpreadsheet_();
    const user = requireSession_(ss, token, false);
    saveAvailabilityForUser_(ss, user.id, user.name, availability);
    SpreadsheetApp.flush();
    return buildSessionData_(ss, findUserById_(ss, user.id));
  } finally {
    lock.releaseLock();
  }
}

function adminSaveAvailability(token, targetUserId, availability) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = getOrCreateSpreadsheet_();
    requireSession_(ss, token, true);
    const target = findUserById_(ss, targetUserId);
    if (!target || !target.active) throw new Error('Membro não encontrado.');
    saveAvailabilityForUser_(ss, target.id, target.name, availability);
    SpreadsheetApp.flush();
    return buildAdminData_(ss);
  } finally {
    lock.releaseLock();
  }
}

function getAdminData(token) {
  const ss = getOrCreateSpreadsheet_();
  requireSession_(ss, token, true);
  return buildAdminData_(ss);
}

function adminAddMember(token, payload) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = getOrCreateSpreadsheet_();
    requireSession_(ss, token, true);
    const name = cleanName_(payload && payload.name);
    const department = validateDepartment_(payload && payload.department, true);
    if (name.length < 3) throw new Error('Digite um nome válido.');

    const users = readUsers_(ss, true);
    if (users.some(u => u.active && normalizeName_(u.name) === normalizeName_(name))) {
      throw new Error('Já existe um membro ativo com esse nome.');
    }

    const id = Utilities.getUuid();
    const now = new Date();
    ss.getSheetByName(APP_CONFIG.USERS_SHEET).appendRow([
      id, name, '', '', '', '', department || '', '', now, now, true
    ]);
    ensureAvailabilityRow_(ss, id, name);
    SpreadsheetApp.flush();
    return buildAdminData_(ss);
  } finally {
    lock.releaseLock();
  }
}

function adminEditMember(token, userId, payload) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = getOrCreateSpreadsheet_();
    requireSession_(ss, token, true);
    const target = findUserById_(ss, userId);
    if (!target || !target.active) throw new Error('Membro não encontrado.');

    const name = cleanName_(payload && payload.name);
    const department = validateDepartment_(payload && payload.department, true);
    if (name.length < 3) throw new Error('Digite um nome válido.');

    const users = readUsers_(ss, true);
    if (users.some(u => u.active && u.id !== target.id && normalizeName_(u.name) === normalizeName_(name))) {
      throw new Error('Já existe outro membro ativo com esse nome.');
    }

    const userSheet = ss.getSheetByName(APP_CONFIG.USERS_SHEET);
    userSheet.getRange(target.row, 2).setValue(name);
    userSheet.getRange(target.row, 7).setValue(department || '');
    userSheet.getRange(target.row, 10).setValue(new Date());

    if (!isAdminDepartment_(department)) revokeAdminAuthorization_(ss, target.id, target.cpfHash, target.rgHash);

    const avRow = findAvailabilityRow_(ss, target.id);
    if (avRow) ss.getSheetByName(APP_CONFIG.AVAILABILITY_SHEET).getRange(avRow, 2).setValue(name);

    SpreadsheetApp.flush();
    return buildAdminData_(ss);
  } finally {
    lock.releaseLock();
  }
}

function adminRemoveMember(token, userId) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = getOrCreateSpreadsheet_();
    const admin = requireSession_(ss, token, true);
    if (String(admin.id) === String(userId)) throw new Error('Você não pode remover o próprio cadastro enquanto estiver conectado.');

    const target = findUserById_(ss, userId);
    if (!target || !target.active) throw new Error('Membro não encontrado.');

    const userSheet = ss.getSheetByName(APP_CONFIG.USERS_SHEET);
    userSheet.getRange(target.row, 11).setValue(false);
    userSheet.getRange(target.row, 10).setValue(new Date());

    revokeAdminAuthorization_(ss, target.id, target.cpfHash, target.rgHash);

    const avRow = findAvailabilityRow_(ss, target.id);
    if (avRow) ss.getSheetByName(APP_CONFIG.AVAILABILITY_SHEET).deleteRow(avRow);

    SpreadsheetApp.flush();
    return buildAdminData_(ss);
  } finally {
    lock.releaseLock();
  }
}

function adminAuthorizeMember(token, userId) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = getOrCreateSpreadsheet_();
    const admin = requireSession_(ss, token, true);
    const target = findUserById_(ss, userId);
    if (!target || !target.active) throw new Error('Membro não encontrado.');
    if (!isAdminDepartment_(target.department)) throw new Error('Somente membros de Gestão Ágil ou Orientador podem receber permissão administrativa.');
    if (!target.cpfHash || !target.rgHash || !target.passwordHash) throw new Error('O membro precisa concluir o cadastro com CPF, RG e senha antes de ser autorizado.');
    upsertAdminAuthorization_(ss, target, admin.name);
    SpreadsheetApp.flush();
    return buildAdminData_(ss);
  } finally {
    lock.releaseLock();
  }
}

function adminRevokeMember(token, userId) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = getOrCreateSpreadsheet_();
    const admin = requireSession_(ss, token, true);
    if (String(admin.id) === String(userId)) throw new Error('Você não pode revogar a própria permissão enquanto estiver conectado.');
    const target = findUserById_(ss, userId);
    if (!target || !target.active) throw new Error('Membro não encontrado.');
    revokeAdminAuthorization_(ss, target.id, target.cpfHash, target.rgHash);
    SpreadsheetApp.flush();
    return buildAdminData_(ss);
  } finally {
    lock.releaseLock();
  }
}

function getDataSpreadsheetUrl(token) {
  const ss = getOrCreateSpreadsheet_();
  requireSession_(ss, token, true);
  return ss.getUrl();
}

// -------------------- BANCO DE DADOS --------------------

function getOrCreateSpreadsheet_() {
  const props = PropertiesService.getScriptProperties();
  let id = props.getProperty(APP_CONFIG.SPREADSHEET_PROPERTY);
  let ss = null;

  if (id) {
    try { ss = SpreadsheetApp.openById(id); } catch (e) { ss = null; }
  }

  if (!ss) {
    ss = SpreadsheetApp.create(APP_CONFIG.SPREADSHEET_NAME);
    props.setProperty(APP_CONFIG.SPREADSHEET_PROPERTY, ss.getId());
  }

  initializeDatabase_(ss);
  return ss;
}

function initializeDatabase_(ss) {
  let users = ss.getSheetByName(APP_CONFIG.USERS_SHEET);
  if (!users) {
    const first = ss.getSheets()[0];
    if (first && ss.getSheets().length === 1 && first.getLastRow() === 0) {
      users = first;
      users.setName(APP_CONFIG.USERS_SHEET);
    } else {
      users = ss.insertSheet(APP_CONFIG.USERS_SHEET);
    }
  }

  let availability = ss.getSheetByName(APP_CONFIG.AVAILABILITY_SHEET);
  if (!availability) availability = ss.insertSheet(APP_CONFIG.AVAILABILITY_SHEET);

  let admins = ss.getSheetByName(APP_CONFIG.ADMINS_SHEET);
  if (!admins) admins = ss.insertSheet(APP_CONFIG.ADMINS_SHEET);

  const userHeaders = ['ID', 'Nome', 'CPFHash', 'CPFMascarado', 'RGHash', 'RGMascarado', 'Departamento', 'SenhaHash', 'CriadoEm', 'AtualizadoEm', 'Ativo'];
  const avHeaders = ['UserID', 'Nome', 'Respondido', 'AtualizadoEm', ...getSlotKeys_()];
  const adminHeaders = ['UserID', 'Nome', 'CPFHash', 'RGHash', 'Departamento', 'Ativo', 'AutorizadoEm', 'AutorizadoPor'];

  ensureSheetSize_(users, 2, userHeaders.length);
  ensureSheetSize_(availability, 2, avHeaders.length);
  ensureSheetSize_(admins, 2, adminHeaders.length);

  if (users.getRange(1, 1).getValue() !== 'ID') {
    users.clear();
    users.getRange(1, 1, 1, userHeaders.length).setValues([userHeaders]);
  }
  if (availability.getRange(1, 1).getValue() !== 'UserID') {
    availability.clear();
    availability.getRange(1, 1, 1, avHeaders.length).setValues([avHeaders]);
  }
  if (admins.getRange(1, 1).getValue() !== 'UserID') {
    admins.clear();
    admins.getRange(1, 1, 1, adminHeaders.length).setValues([adminHeaders]);
  }

  if (users.getLastRow() < 2) {
    seedInitialUsers_(ss, users, availability, userHeaders.length, avHeaders.length);
  }

  users.setFrozenRows(1);
  availability.setFrozenRows(1);
  admins.setFrozenRows(1);
  users.getRange(1, 1, 1, userHeaders.length).setFontWeight('bold');
  availability.getRange(1, 1, 1, avHeaders.length).setFontWeight('bold');
  admins.getRange(1, 1, 1, adminHeaders.length).setFontWeight('bold');
  users.setColumnWidth(2, 320);
  users.setColumnWidth(7, 150);
  availability.setColumnWidth(2, 320);
  admins.setColumnWidth(2, 320);
  admins.setColumnWidth(5, 150);
}


function seedInitialUsers_(ss, usersSheet, availabilitySheet, userHeaderCount, avHeaderCount) {
  const now = new Date();
  const userRows = [];
  const avRows = [];
  let migrated = false;

  // Migração automática da versão anterior, quando ela existir no mesmo projeto Apps Script.
  const legacyId = PropertiesService.getScriptProperties().getProperty('PET_GESTAO_AGIL_SPREADSHEET_ID');
  if (legacyId) {
    try {
      const legacySs = SpreadsheetApp.openById(legacyId);
      const legacySheet = legacySs.getSheetByName('Dados');
      if (legacySheet && legacySheet.getLastRow() >= 2) {
        const legacyHeaders = legacySheet.getRange(1, 1, 1, legacySheet.getLastColumn()).getValues()[0];
        if (legacyHeaders[0] === 'Ordem' && legacyHeaders[1] === 'Nome') {
          const legacyValues = legacySheet.getRange(2, 1, legacySheet.getLastRow() - 1, legacySheet.getLastColumn()).getValues();
          const slotKeys = getSlotKeys_();
          legacyValues.forEach(row => {
            const name = String(row[1] || '').trim();
            if (!name || name.indexOf('VAGA EM ABERTO') >= 0) return;
            const id = Utilities.getUuid();
            const submitted = row[2] === true;
            const updatedAt = row[3] || '';
            const slots = slotKeys.map((_, idx) => row[4 + idx] === true);
            userRows.push([id, name, '', '', '', '', '', '', now, now, true]);
            avRows.push([id, name, submitted, updatedAt, ...slots]);
          });
          migrated = userRows.length > 0;
        }
      }
    } catch (e) {
      migrated = false;
      userRows.length = 0;
      avRows.length = 0;
    }
  }

  if (!migrated) {
    DEFAULT_MEMBERS.forEach(name => {
      const id = Utilities.getUuid();
      userRows.push([id, name, '', '', '', '', '', '', now, now, true]);
      avRows.push([id, name, false, '', ...getSlotKeys_().map(() => false)]);
    });
  }

  if (userRows.length) usersSheet.getRange(2, 1, userRows.length, userHeaderCount).setValues(userRows);
  if (avRows.length) availabilitySheet.getRange(2, 1, avRows.length, avHeaderCount).setValues(avRows);
}

function ensureSheetSize_(sheet, minRows, minColumns) {
  if (sheet.getMaxRows() < minRows) sheet.insertRowsAfter(sheet.getMaxRows(), minRows - sheet.getMaxRows());
  if (sheet.getMaxColumns() < minColumns) sheet.insertColumnsAfter(sheet.getMaxColumns(), minColumns - sheet.getMaxColumns());
}

function readUsers_(ss, includeInactive) {
  const sheet = ss.getSheetByName(APP_CONFIG.USERS_SHEET);
  const last = sheet.getLastRow();
  if (last < 2) return [];
  const values = sheet.getRange(2, 1, last - 1, 11).getValues();
  return values.map((r, i) => ({
    row: i + 2,
    id: String(r[0] || ''),
    name: String(r[1] || '').trim(),
    cpfHash: String(r[2] || ''),
    cpfMasked: String(r[3] || ''),
    rgHash: String(r[4] || ''),
    rgMasked: String(r[5] || ''),
    department: String(r[6] || ''),
    passwordHash: String(r[7] || ''),
    createdAt: r[8] || '',
    updatedAt: r[9] || '',
    active: r[10] !== false
  })).filter(u => u.id && u.name && (includeInactive || u.active));
}

function findUserById_(ss, id) {
  return readUsers_(ss, true).find(u => u.id === String(id)) || null;
}

function ensureAvailabilityRow_(ss, userId, name) {
  const sheet = ss.getSheetByName(APP_CONFIG.AVAILABILITY_SHEET);
  if (findAvailabilityRow_(ss, userId)) return;
  sheet.appendRow([userId, name, false, '', ...getSlotKeys_().map(() => false)]);
}

function findAvailabilityRow_(ss, userId) {
  const sheet = ss.getSheetByName(APP_CONFIG.AVAILABILITY_SHEET);
  const last = sheet.getLastRow();
  if (last < 2) return null;
  const ids = sheet.getRange(2, 1, last - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) {
    if (String(ids[i][0]) === String(userId)) return i + 2;
  }
  return null;
}

function readAvailability_(ss) {
  const sheet = ss.getSheetByName(APP_CONFIG.AVAILABILITY_SHEET);
  const last = sheet.getLastRow();
  const result = {};
  if (last < 2) return result;
  const headers = ['UserID', 'Nome', 'Respondido', 'AtualizadoEm', ...getSlotKeys_()];
  const rows = sheet.getRange(2, 1, last - 1, headers.length).getValues();
  const keys = getSlotKeys_();
  rows.forEach(r => {
    const uid = String(r[0] || '');
    if (!uid) return;
    const slots = {};
    keys.forEach((key, idx) => { slots[key] = r[4 + idx] === true; });
    result[uid] = {
      name: String(r[1] || ''),
      submitted: r[2] === true,
      updatedAt: serializeDate_(r[3]),
      slots: slots
    };
  });
  return result;
}

function saveAvailabilityForUser_(ss, userId, name, availability) {
  ensureAvailabilityRow_(ss, userId, name);
  const row = findAvailabilityRow_(ss, userId);
  const sheet = ss.getSheetByName(APP_CONFIG.AVAILABILITY_SHEET);
  const values = getSlotKeys_().map(key => Boolean(availability && availability[key]));
  sheet.getRange(row, 2, 1, 3 + values.length).setValues([[name, true, new Date(), ...values]]);
}

function buildSessionData_(ss, user) {
  const availability = readAvailability_(ss);
  const mine = availability[user.id] || { submitted: false, updatedAt: '', slots: emptySlots_() };
  const session = {
    user: publicUser_(ss, user),
    ownAvailability: mine.slots || emptySlots_(),
    submitted: mine.submitted === true,
    availabilityUpdatedAt: mine.updatedAt || '',
    departments: DEPARTMENTS,
    days: DAYS,
    timeSlots: TIME_SLOTS,
    adminData: isAuthorizedAdmin_(ss, user) ? buildAdminData_(ss) : null
  };
  return session;
}

function buildAdminData_(ss) {
  const users = readUsers_(ss, false);
  const availability = readAvailability_(ss);
  const members = users.map(u => {
    const av = availability[u.id] || {};
    return {
      id: u.id,
      name: u.name,
      department: u.department || 'Pendente',
      registered: Boolean(u.passwordHash),
      adminEligible: isAdminDepartment_(u.department),
      adminAuthorized: isAuthorizedAdmin_(ss, u),
      submitted: av.submitted === true,
      updatedAt: av.updatedAt || ''
    };
  });
  const db = {};
  members.forEach(m => {
    db[m.id] = (availability[m.id] && availability[m.id].slots) || emptySlots_();
  });
  return {
    members: members,
    availability: db,
    spreadsheetUrl: ss.getUrl(),
    updatedAt: new Date().toISOString()
  };
}

function publicUser_(ss, u) {
  const eligible = isAdminDepartment_(u.department);
  const authorized = isAuthorizedAdmin_(ss, u);
  return {
    id: u.id,
    name: u.name,
    department: u.department || 'Pendente',
    isAdmin: authorized,
    adminPending: eligible && !authorized
  };
}

// -------------------- SEGURANÇA ADMINISTRATIVA --------------------

function readAdminAuthorizations_(ss) {
  const sheet = ss.getSheetByName(APP_CONFIG.ADMINS_SHEET);
  const last = sheet.getLastRow();
  if (last < 2) return [];
  return sheet.getRange(2, 1, last - 1, 8).getValues().map((r, i) => ({
    row: i + 2,
    userId: String(r[0] || ''),
    name: String(r[1] || ''),
    cpfHash: String(r[2] || ''),
    rgHash: String(r[3] || ''),
    department: String(r[4] || ''),
    active: r[5] === true,
    authorizedAt: r[6] || '',
    authorizedBy: String(r[7] || '')
  }));
}

function isAuthorizedAdminIdentity_(ss, cpfHash, rgHash) {
  if (!cpfHash || !rgHash) return false;
  return readAdminAuthorizations_(ss).some(a => a.active && a.cpfHash === cpfHash && a.rgHash === rgHash);
}

function isAuthorizedAdmin_(ss, user) {
  if (!user || !user.active || !isAdminDepartment_(user.department) || !user.cpfHash || !user.rgHash) return false;
  return readAdminAuthorizations_(ss).some(a => a.active && (
    (a.userId && a.userId === user.id) ||
    (a.cpfHash === user.cpfHash && a.rgHash === user.rgHash)
  ));
}

function upsertAdminAuthorization_(ss, user, authorizedBy) {
  if (!user || !user.id || !user.cpfHash || !user.rgHash || !isAdminDepartment_(user.department)) {
    throw new Error('Não é possível autorizar este perfil como administrador.');
  }
  const sheet = ss.getSheetByName(APP_CONFIG.ADMINS_SHEET);
  const rows = readAdminAuthorizations_(ss);
  const existing = rows.find(a => a.userId === user.id || (a.cpfHash === user.cpfHash && a.rgHash === user.rgHash));
  const values = [[user.id, user.name, user.cpfHash, user.rgHash, user.department, true, new Date(), authorizedBy || 'ADMIN']];
  if (existing) sheet.getRange(existing.row, 1, 1, 8).setValues(values);
  else sheet.appendRow(values[0]);
}

function revokeAdminAuthorization_(ss, userId, cpfHash, rgHash) {
  const sheet = ss.getSheetByName(APP_CONFIG.ADMINS_SHEET);
  const rows = readAdminAuthorizations_(ss);
  rows.forEach(a => {
    const same = (userId && a.userId === String(userId)) || (cpfHash && rgHash && a.cpfHash === cpfHash && a.rgHash === rgHash);
    if (same && a.active) sheet.getRange(a.row, 6).setValue(false);
  });
}

function isValidBootstrapKey_(supplied) {
  const configured = PropertiesService.getScriptProperties().getProperty(APP_CONFIG.ADMIN_BOOTSTRAP_KEY_PROPERTY);
  if (!configured) return false;
  return safeEquals_(String(configured).trim().toUpperCase(), String(supplied || '').trim().toUpperCase());
}

function consumeBootstrapKey_() {
  PropertiesService.getScriptProperties().deleteProperty(APP_CONFIG.ADMIN_BOOTSTRAP_KEY_PROPERTY);
}

// -------------------- AUTENTICAÇÃO --------------------

function createSessionToken_(userId) {
  const payload = {
    uid: String(userId),
    exp: Date.now() + APP_CONFIG.SESSION_HOURS * 60 * 60 * 1000,
    nonce: Utilities.getUuid().slice(0, 8)
  };
  const encoded = Utilities.base64EncodeWebSafe(JSON.stringify(payload), Utilities.Charset.UTF_8).replace(/=+$/g, '');
  const signature = sign_(encoded);
  return encoded + '.' + signature;
}

function requireSession_(ss, token, requireAdmin) {
  const value = String(token || '');
  const parts = value.split('.');
  if (parts.length !== 2) throw new Error('Sessão inválida. Entre novamente.');
  if (!safeEquals_(sign_(parts[0]), parts[1])) throw new Error('Sessão inválida. Entre novamente.');

  let payload;
  try {
    payload = JSON.parse(Utilities.newBlob(Utilities.base64DecodeWebSafe(parts[0])).getDataAsString());
  } catch (e) {
    throw new Error('Sessão inválida. Entre novamente.');
  }

  if (!payload.uid || Number(payload.exp) < Date.now()) throw new Error('Sua sessão expirou. Entre novamente.');
  const user = findUserById_(ss, payload.uid);
  if (!user || !user.active) throw new Error('Cadastro inativo ou removido.');
  if (requireAdmin && !isAuthorizedAdmin_(ss, user)) throw new Error('Acesso administrativo não autorizado. Seu perfil precisa estar na lista de administradores aprovados.');
  return user;
}

function sign_(text) {
  const bytes = Utilities.computeHmacSha256Signature(String(text), getSecret_());
  return Utilities.base64EncodeWebSafe(bytes).replace(/=+$/g, '');
}

function getSecret_() {
  const props = PropertiesService.getScriptProperties();
  let secret = props.getProperty(APP_CONFIG.SECRET_PROPERTY);
  if (!secret) {
    secret = Utilities.getUuid() + Utilities.getUuid();
    props.setProperty(APP_CONFIG.SECRET_PROPERTY, secret);
  }
  return secret;
}

function hashIdentity_(value) {
  return sha256Hex_(getSecret_() + '|IDENTITY|' + String(value));
}

function hashPassword_(userId, password) {
  return sha256Hex_(getSecret_() + '|PASSWORD|' + String(userId) + '|' + String(password || '').trim().toUpperCase());
}

function sha256Hex_(text) {
  const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(text), Utilities.Charset.UTF_8);
  return bytes.map(b => ('0' + ((b < 0 ? b + 256 : b).toString(16))).slice(-2)).join('');
}

function safeEquals_(a, b) {
  a = String(a || '');
  b = String(b || '');
  if (a.length !== b.length) return false;
  let diff = 0;
  for (let i = 0; i < a.length; i++) diff |= a.charCodeAt(i) ^ b.charCodeAt(i);
  return diff === 0;
}

function generatePassword_() {
  return Utilities.getUuid().replace(/-/g, '').slice(0, 8).toUpperCase();
}

// -------------------- VALIDAÇÃO / UTILITÁRIOS --------------------

function validateRegistrationPayload_(payload) {
  const name = cleanName_(payload && payload.name);
  const cpf = normalizeCpf_(payload && payload.cpf);
  const rg = normalizeRg_(payload && payload.rg);
  const department = validateDepartment_(payload && payload.department, false);

  if (name.length < 3) throw new Error('Informe seu nome completo.');
  if (!isValidCpf_(cpf)) throw new Error('CPF inválido. Confira os 11 dígitos.');
  if (rg.length < 5) throw new Error('RG inválido. Confira o número informado.');
  return { name: name, cpf: cpf, rg: rg, department: department };
}

function validateDepartment_(value, allowBlank) {
  const department = String(value || '').trim();
  if (allowBlank && !department) return '';
  if (!DEPARTMENTS.includes(department)) throw new Error('Selecione um departamento válido.');
  return department;
}

function cleanName_(value) {
  return String(value || '').trim().replace(/\s+/g, ' ').slice(0, 120);
}

function normalizeName_(value) {
  return cleanName_(value).toUpperCase();
}

function normalizeCpf_(value) {
  return String(value || '').replace(/\D/g, '');
}

function normalizeRg_(value) {
  return String(value || '').toUpperCase().replace(/[^0-9A-Z]/g, '').slice(0, 20);
}

function isValidCpf_(cpf) {
  if (!/^\d{11}$/.test(cpf) || /^(\d)\1{10}$/.test(cpf)) return false;
  let sum = 0;
  for (let i = 0; i < 9; i++) sum += Number(cpf[i]) * (10 - i);
  let d1 = (sum * 10) % 11;
  if (d1 === 10) d1 = 0;
  if (d1 !== Number(cpf[9])) return false;
  sum = 0;
  for (let i = 0; i < 10; i++) sum += Number(cpf[i]) * (11 - i);
  let d2 = (sum * 10) % 11;
  if (d2 === 10) d2 = 0;
  return d2 === Number(cpf[10]);
}

function maskCpf_(cpf) {
  return '***.***.***-' + String(cpf).slice(-2);
}

function maskRg_(rg) {
  const s = String(rg || '');
  return s.length <= 3 ? '***' : '***' + s.slice(-3);
}

function isAdminDepartment_(department) {
  return ADMIN_DEPARTMENTS.includes(String(department || '').trim());
}

function getSlotKeys_() {
  const keys = [];
  for (let d = 0; d < DAYS.length; d++) {
    for (let s = 0; s < TIME_SLOTS.length; s++) keys.push(d + '_' + s);
  }
  return keys;
}

function emptySlots_() {
  const obj = {};
  getSlotKeys_().forEach(k => obj[k] = false);
  return obj;
}

function serializeDate_(value) {
  if (value instanceof Date && !isNaN(value.getTime())) return value.toISOString();
  return value ? String(value) : '';
}
