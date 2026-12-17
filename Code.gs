/**
 * TaskFlow - Google Apps Script Backend
 * Lưu trữ dữ liệu trên Google Sheets được khởi tạo khi thiết lập lần đầu.
 */

/* ============================================================================
 * 1. CẤU HÌNH ỨNG DỤNG & MA TRẬN PHÂN QUYỀN
 * ========================================================================== */

const APP = {
  VERSION: '1.1',
  TASKS: 'Tasks',
  USERS: 'Users',
  PROJECTS: 'Projects',
  CHAT: 'WorkspaceChat',
  CHAT_REACTIONS: 'ChatReactions',
  CHAT_REACTION_EVENTS: 'ChatReactionEvents',
  HISTORY: 'TaskHistory',
  COMMENTS: 'TaskComments',
  CHECKLIST: 'TaskChecklist',
  HEADERS: [
    'ID', 'Title', 'Description', 'Status', 'Priority', 'Assignee',
    'Start', 'Due', 'Tags', 'Recurrence', 'Archived', 'CalendarEventId',
    'CreatedAt', 'UpdatedAt', 'Project', 'ProjectID'
  ]
};

const CHAT_REACTION_EMOJIS = ['👍', '❤️', '😂', '😮', '😢', '🙏'];
const CHAT_REACTION_EVENT_BATCH_SIZE = 200;
const CHAT_BACKUP_MAX_ATTACHMENT_BYTES = 20 * 1024 * 1024;
const CHAT_BACKUP_MAX_ATTACHMENT_FILE_BYTES = 5 * 1024 * 1024;

let DB_CACHE_ID = '';
let DB_CACHE = null;

const VALID_ROLES = ['admin', 'manager', 'member', 'viewer'];

const ROLE_PERMS = {
  admin:   { manageUsers: true,  manageSettings: true,  manageProjects: true,  deleteTask: true,  manageAllTasks: true,  createTask: true,  assignTask: true,  commentTask: true },
  manager: { manageUsers: false, manageSettings: false, manageProjects: true,  deleteTask: false, manageAllTasks: true,  createTask: true,  assignTask: true,  commentTask: true },
  member:  { manageUsers: false, manageSettings: false, manageProjects: false, deleteTask: false, manageAllTasks: false, createTask: true,  assignTask: false, commentTask: true },
  viewer:  { manageUsers: false, manageSettings: false, manageProjects: false, deleteTask: false, manageAllTasks: false, createTask: false, assignTask: false, commentTask: false }
};

function normalizeRole_(role) {
  const r = String(role || '').trim().toLowerCase();
  return VALID_ROLES.indexOf(r) >= 0 ? r : 'member';
}

function can_(user, perm) {
  const perms = ROLE_PERMS[normalizeRole_(user && user.role)];
  return !!(perms && perms[perm]);
}


/* ============================================================================
 * 2. ĐIỂM VÀO WEB APP & BỘ ĐỊNH TUYẾN API
 * ========================================================================== */

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Quản lý công việc')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function api(action, payload) {
  payload = payload || {};

  // Các API công khai (chưa cần phiên đăng nhập)
  if (action === 'status') return getStatus_();
  if (action === 'initialize') return initialize_(payload);
  if (action === 'login') return login_(payload);
  if (action === 'logout') {
    CacheService.getScriptCache().remove('sess:' + payload.token);
    return { ok: true };
  }

  // Các API yêu cầu đăng nhập
  const user = requireUser_(payload.token);
  switch (action) {
    // Task & trạng thái
    case 'list': return listTasks_(user, payload);
    case 'saveProject': return saveProject_(user, payload);
    case 'archiveProject': return archiveProject_(user, payload);
    case 'chatMessages': return chatMessages_(user, payload);
    case 'sendChatMessage': return sendChatMessage_(user, payload);
    case 'toggleChatReaction': return toggleChatReaction_(user, payload);
    case 'chatAttachment': return chatAttachment_(user, payload);
    case 'saveTask': return saveTask_(user, payload.task || {});
    case 'archiveTask': return archiveTask_(user, payload.id, true);
    case 'restoreTask': return archiveTask_(user, payload.id, false);
    case 'deleteTask': return deleteTask_(user, payload.id);

    // Thành viên & phân quyền
    case 'users': return requireAdmin_(user) && listUsers_();
    case 'createUser': return createUser_(requireAdmin_(user) && user, payload);
    case 'setActive': return setActive_(requireAdmin_(user) && user, payload);
    case 'setUserRole': return setUserRole_(requireAdmin_(user) && user, payload);
    case 'changePassword': return changePassword_(user, payload);
    case 'resetPassword': return resetPassword_(user, payload);

    // Lịch sử, bình luận & checklist
    case 'history': return taskHistory_(user, payload.id);
    case 'comments': return taskComments_(user, payload.id);
    case 'addComment': return addTaskComment_(user, payload);
    case 'checklist': return taskChecklist_(user, payload.id);
    case 'addChecklistItem': return addChecklistItem_(user, payload);
    case 'setChecklistItem': return setChecklistItem_(user, payload);
    case 'deleteChecklistItem': return deleteChecklistItem_(user, payload);

    // Thông báo & báo cáo
    case 'notifications': return notifications_(user);
    case 'report': return report_(user, payload);

    // Sao lưu, khôi phục & nhắc việc
    case 'backupData': return backupData_(user);
    case 'restoreData': return restoreData_(user, payload.data);
    case 'reminderConfig': return reminderConfig_();
    case 'saveReminderConfig': return saveReminderConfig_(user, payload);

    default:
      throw new Error('Yêu cầu không hợp lệ.');
  }
}


/* ============================================================================
 * 3. KHỞI TẠO & KẾT NỐI GOOGLE SHEETS
 * ========================================================================== */

function getStatus_() {
  const p = PropertiesService.getScriptProperties();
  return {
    ready: !!p.getProperty('DB_ID'),
    hasAdmin: !!p.getProperty('ADMIN_CREATED'),
    app: 'Task Manager ' + APP.VERSION
  };
}

function initialize_(p) {
  if (getStatus_().ready) throw new Error('Ứng dụng đã được thiết lập.');

  const name = String(p.fileName || 'Quản lý công việc').trim();
  if (!name || !p.adminName || !p.adminEmail || !p.adminPassword || String(p.adminPassword).length < 8) {
    throw new Error('Vui lòng nhập tên file, thông tin admin và mật khẩu từ 8 ký tự.');
  }

  const ss = SpreadsheetApp.create(name);

  const tasks = ss.getSheets()[0];
  tasks.setName(APP.TASKS);
  tasks.appendRow(APP.HEADERS);
  tasks.setFrozenRows(1);

  const users = ss.insertSheet(APP.USERS);
  users.appendRow(['Email', 'Name', 'Salt', 'PasswordHash', 'Role', 'Active', 'CreatedAt']);
  users.setFrozenRows(1);

  const history = ss.insertSheet(APP.HISTORY);
  history.appendRow(['TaskID', 'Timestamp', 'ActorEmail', 'Field', 'OldValue', 'NewValue']);
  history.setFrozenRows(1);

  const projects = ss.insertSheet(APP.PROJECTS);
  projects.appendRow(['ID', 'Name', 'Description', 'Status', 'CreatedAt', 'UpdatedAt']);
  projects.setFrozenRows(1);

  const chat = ss.insertSheet(APP.CHAT);
  chat.appendRow([
    'ID', 'SenderEmail', 'SenderName', 'Text', 'AttachmentFileId',
    'AttachmentName', 'AttachmentMimeType', 'AttachmentSize', 'CreatedAt'
  ]);
  chat.setFrozenRows(1);

  const chatReactions = ss.insertSheet(APP.CHAT_REACTIONS);
  chatReactions.appendRow(['Key', 'MessageID', 'UserEmail', 'Emoji', 'EventSequence', 'UpdatedAt']);
  chatReactions.setFrozenRows(1);

  const chatReactionEvents = ss.insertSheet(APP.CHAT_REACTION_EVENTS);
  chatReactionEvents.appendRow(['MessageID', 'UserEmail', 'PreviousEmoji', 'Emoji', 'UpdatedAt']);
  chatReactionEvents.setFrozenRows(1);

  const props = PropertiesService.getScriptProperties();
  props.setProperty('DB_ID', ss.getId());
  props.setProperty('PROJECTS_MIGRATED', '1');

  const email = String(p.adminEmail).trim().toLowerCase();
  addUser_(email, String(p.adminName).trim(), String(p.adminPassword), 'admin');
  props.setProperty('ADMIN_CREATED', '1');

  return {
    ok: true,
    spreadsheetUrl: ss.getUrl(),
    message: 'Đã tạo file dữ liệu và tài khoản admin.'
  };
}

function db_() {
  const id = PropertiesService.getScriptProperties().getProperty('DB_ID');
  if (!id) throw new Error('Chưa thiết lập file dữ liệu.');
  if (!DB_CACHE || DB_CACHE_ID !== id) {
    DB_CACHE = SpreadsheetApp.openById(id);
    DB_CACHE_ID = id;
  }
  return DB_CACHE;
}

function sheet_(name) {
  const s = db_().getSheetByName(name);
  if (!s) throw new Error('Missing sheet ' + name);
  if (name === APP.TASKS && s.getRange(1, 15).getValue() !== 'Project') {
    s.getRange(1, 15).setValue('Project');
  }
  return s;
}

function ensureProjectSchema_() {
  const ss = db_();
  let projects = ss.getSheetByName(APP.PROJECTS);
  if (!projects) {
    projects = ss.insertSheet(APP.PROJECTS);
    projects.appendRow(['ID', 'Name', 'Description', 'Status', 'CreatedAt', 'UpdatedAt']);
    projects.setFrozenRows(1);
  }

  const tasks = sheet_(APP.TASKS);
  if (tasks.getRange(1, 16).getValue() !== 'ProjectID') {
    tasks.getRange(1, 16).setValue('ProjectID');
  }

  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('PROJECTS_MIGRATED') === '1') return;

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    if (props.getProperty('PROJECTS_MIGRATED') === '1') return;

    const rows = projects.getDataRange().getValues();
    const byName = {};
    rows.slice(1).forEach(function (r) {
      const name = String(r[1] || '').trim();
      if (name) byName[name.toLowerCase()] = String(r[0] || '');
    });

    const taskRows = tasks.getDataRange().getValues();
    const now = new Date();
    const newProjects = [];
    const updates = [];
    for (let i = 1; i < taskRows.length; i++) {
      const row = taskRows[i];
      if (!row[0]) continue;
      const name = String(row[14] || '').trim();
      let projectId = String(row[15] || '');
      if (name && !projectId) {
        projectId = byName[name.toLowerCase()] || Utilities.getUuid();
        if (!byName[name.toLowerCase()]) {
          byName[name.toLowerCase()] = projectId;
          newProjects.push([projectId, name, '', 'active', now, now]);
        }
        updates.push({ row: i + 1, id: projectId });
      } else if (projectId && name && !byName[name.toLowerCase()]) {
        byName[name.toLowerCase()] = projectId;
        newProjects.push([projectId, name, '', 'active', now, now]);
      }
    }

    if (newProjects.length) {
      projects.getRange(projects.getLastRow() + 1, 1, newProjects.length, 6).setValues(newProjects);
    }
    updates.forEach(function (x) { tasks.getRange(x.row, 16).setValue(x.id); });
    props.setProperty('PROJECTS_MIGRATED', '1');
  } finally {
    lock.releaseLock();
  }
}

function allProjects_() {
  const ss = db_();
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('PROJECTS_MIGRATED') !== '1' || !ss.getSheetByName(APP.PROJECTS)) {
    ensureProjectSchema_();
  }
  return sheet_(APP.PROJECTS).getDataRange().getValues().slice(1)
    .filter(r => r[0] && r[1])
    .map(r => ({
      id: String(r[0]),
      name: String(r[1]),
      description: String(r[2] || ''),
      status: String(r[3] || 'active'),
      createdAt: r[4] instanceof Date ? r[4].toISOString() : String(r[4] || ''),
      updatedAt: r[5] instanceof Date ? r[5].toISOString() : String(r[5] || '')
    }));
}

function saveProject_(user, payload) {
  if (!can_(user, 'manageProjects')) throw new Error('Chỉ admin hoặc quản lý được phép quản lý dự án.');
  ensureProjectSchema_();

  const id = String(payload.id || '');
  const name = String(payload.name || '').trim();
  const description = String(payload.description || '').trim();
  if (!name || name.length > 100) throw new Error('Tên dự án không được để trống và tối đa 100 ký tự.');
  if (description.length > 1000) throw new Error('Mô tả dự án không được dài quá 1.000 ký tự.');

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const projects = allProjects_();
    const existing = id ? projects.find(p => p.id === id) : null;
    if (id && !existing) throw new Error('Không tìm thấy dự án.');
    if (projects.some(p => p.id !== id && p.name.toLowerCase() === name.toLowerCase())) {
      throw new Error('Tên dự án này đã tồn tại.');
    }

    const now = new Date();
    const projectId = existing ? existing.id : Utilities.getUuid();
    const row = [
      projectId, name, description, existing ? existing.status : 'active',
      existing ? existing.createdAt : now, now
    ];
    const s = sheet_(APP.PROJECTS);
    if (existing) {
      const values = s.getDataRange().getValues();
      const index = values.findIndex((r, i) => i > 0 && String(r[0]) === projectId);
      s.getRange(index + 1, 1, 1, row.length).setValues([row]);
    } else {
      s.appendRow(row);
    }
    return { ok: true, id: projectId };
  } finally {
    lock.releaseLock();
  }
}

function archiveProject_(user, payload) {
  if (!can_(user, 'manageProjects')) throw new Error('Chỉ admin hoặc quản lý được phép quản lý dự án.');
  ensureProjectSchema_();
  const id = String(payload.id || '');
  if (typeof payload.archived !== 'boolean') throw new Error('Trạng thái lưu trữ dự án không hợp lệ.');
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const project = allProjects_().find(p => p.id === id);
    if (!project) throw new Error('Không tìm thấy dự án.');

    const s = sheet_(APP.PROJECTS);
    const values = s.getDataRange().getValues();
    const index = values.findIndex((r, i) => i > 0 && String(r[0]) === id);
    const status = payload.archived ? 'archived' : 'active';
    s.getRange(index + 1, 4).setValue(status);
    s.getRange(index + 1, 6).setValue(new Date());
    return { ok: true, status: status };
  } finally {
    lock.releaseLock();
  }
}


/* ============================================================================
 * 4. XÁC THỰC, QUẢN LÝ THÀNH VIÊN & PHÂN QUYỀN
 * ========================================================================== */

function login_(p) {
  const email = String(p.email || '').trim().toLowerCase();
  const found = findUserRow_(email);
  if (found && found.row[5] === true &&
      hash_(String(p.password || ''), found.row[2]) === found.row[3]) {
    const token = Utilities.getUuid();
    const user = {
      email: email,
      name: found.row[1],
      role: normalizeRole_(found.row[4])
    };
    const data = listTasks_(user, { includeArchived: true });
    CacheService.getScriptCache().put('sess:' + token, JSON.stringify(user), 21600);
    return { token: token, user: user, data: data };
  }
  throw new Error('Email hoặc mật khẩu không đúng, hoặc tài khoản đã bị khóa.');
}

function requireUser_(token) {
  if (!token) throw new Error('Phiên đăng nhập đã hết hạn.');
  const s = CacheService.getScriptCache().get('sess:' + token);
  if (!s) throw new Error('Phiên đăng nhập đã hết hạn. Vui lòng đăng nhập lại.');

  // Luôn đồng bộ role và trạng thái active mới nhất từ sheet Users
  const cached = JSON.parse(s);
  const found = findUserRow_(cached.email);
  if (!found) throw new Error('Tài khoản không còn tồn tại.');
  if (found.row[5] !== true) throw new Error('Tài khoản của bạn đã bị khóa.');
  return {
    email: String(found.row[0]).toLowerCase(),
    name: String(found.row[1] || ''),
    role: normalizeRole_(found.row[4])
  };
}

function requireAdmin_(u) {
  if (normalizeRole_(u && u.role) !== 'admin') {
    throw new Error('Chỉ admin được phép thực hiện thao tác này.');
  }
  return true;
}

function findUserRow_(email) {
  const s = sheet_(APP.USERS);
  const lastRow = s.getLastRow();
  if (lastRow < 2) return null;
  const cell = s.getRange(2, 1, lastRow - 1, 1)
    .createTextFinder(String(email || '').trim())
    .matchEntireCell(true)
    .matchCase(false)
    .findNext();
  if (!cell) return null;
  const index = cell.getRow();
  return { sheet: s, index: index, row: s.getRange(index, 1, 1, 7).getValues()[0] };
}

function userRow_(email) {
  const found = findUserRow_(email);
  if (found) return found;
  throw new Error('Không tìm thấy tài khoản.');
}

function hash_(password, salt) {
  return Utilities.base64Encode(
    Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + password)
  );
}

function addUser_(email, name, password, role) {
  const salt = Utilities.getUuid();
  const hash = hash_(password, salt);
  sheet_(APP.USERS).appendRow([email, name, salt, hash, normalizeRole_(role), true, new Date()]);
}

function changePassword_(user, p) {
  const x = userRow_(user.email);
  const old = String(p.currentPassword || '');
  const next = String(p.newPassword || '');

  if (hash_(old, x.row[2]) !== x.row[3]) throw new Error('Mật khẩu hiện tại không đúng.');
  if (next.length < 8) throw new Error('Mật khẩu mới cần có ít nhất 8 ký tự.');
  if (old === next) throw new Error('Mật khẩu mới phải khác mật khẩu hiện tại.');

  const salt = Utilities.getUuid();
  x.sheet.getRange(x.index, 3, 1, 2).setValues([[salt, hash_(next, salt)]]);
  return { ok: true };
}

function resetPassword_(admin, p) {
  requireAdmin_(admin);
  const x = userRow_(p.email);
  const next = String(p.newPassword || '');
  if (next.length < 8) throw new Error('Mật khẩu mới cần có ít nhất 8 ký tự.');

  const salt = Utilities.getUuid();
  x.sheet.getRange(x.index, 3, 1, 2).setValues([[salt, hash_(next, salt)]]);
  return { ok: true };
}

function createUser_(admin, p) {
  if (!admin) throw new Error('Không có quyền.');
  const email = String(p.email || '').trim().toLowerCase();
  const name = String(p.name || '').trim();
  const password = String(p.password || '');
  const roleRaw = String(p.role || 'member').trim().toLowerCase();

  if (VALID_ROLES.indexOf(roleRaw) < 0) throw new Error('Vai trò không hợp lệ.');
  if (!email || !/^\S+@\S+\.\S+$/.test(email) || !name || password.length < 8) {
    throw new Error('Nhập email hợp lệ, tên và mật khẩu từ 8 ký tự.');
  }

  const vals = sheet_(APP.USERS).getDataRange().getValues();
  if (vals.slice(1).some(r => String(r[0]).toLowerCase() === email)) {
    throw new Error('Email này đã tồn tại.');
  }

  addUser_(email, name, password, roleRaw);
  return { ok: true };
}

function listUsers_() {
  return sheet_(APP.USERS).getDataRange().getValues().slice(1)
    .filter(r => r[0])
    .map(r => ({
      email: r[0],
      name: r[1],
      role: normalizeRole_(r[4]),
      active: r[5]
    }));
}

function countActiveAdmins_(rows) {
  return rows.slice(1)
    .filter(r => r[0] && r[5] === true && normalizeRole_(r[4]) === 'admin')
    .length;
}

function setActive_(admin, p) {
  if (!admin) throw new Error('Không có quyền.');
  const target = String(p.email || '').trim().toLowerCase();
  const s = sheet_(APP.USERS);
  const v = s.getDataRange().getValues();

  if (target === String(admin.email || '').toLowerCase() && !p.active) {
    throw new Error('Không thể tự khóa tài khoản của chính mình.');
  }

  for (let i = 1; i < v.length; i++) {
    if (String(v[i][0]).toLowerCase() === target) {
      if (normalizeRole_(v[i][4]) === 'admin' && !p.active && countActiveAdmins_(v) <= 1) {
        throw new Error('Không thể khóa tài khoản admin cuối cùng.');
      }
      s.getRange(i + 1, 6).setValue(!!p.active);
      return { ok: true };
    }
  }
  throw new Error('Không tìm thấy tài khoản.');
}

function setUserRole_(admin, p) {
  if (!admin) throw new Error('Không có quyền.');
  const target = String(p.email || '').trim().toLowerCase();
  const role = String(p.role || '').trim().toLowerCase();

  if (VALID_ROLES.indexOf(role) < 0) throw new Error('Vai trò không hợp lệ.');
  if (target === String(admin.email || '').toLowerCase() && role !== 'admin') {
    throw new Error('Không thể tự hạ vai trò admin của chính mình.');
  }

  const s = sheet_(APP.USERS);
  const v = s.getDataRange().getValues();
  for (let i = 1; i < v.length; i++) {
    if (String(v[i][0]).toLowerCase() === target) {
      if (normalizeRole_(v[i][4]) === 'admin' && role !== 'admin' && v[i][5] === true && countActiveAdmins_(v) <= 1) {
        throw new Error('Hệ thống cần ít nhất một admin đang hoạt động.');
      }
      s.getRange(i + 1, 5).setValue(role);
      return { ok: true, email: target, role: role };
    }
  }
  throw new Error('Không tìm thấy tài khoản.');
}


/* ============================================================================
 * 5. QUẢN LÝ TASK, LƯU TRỮ & LẶP LẠI
 * ========================================================================== */

function dateInput_(v) {
  if (!v) return '';
  const d = v instanceof Date ? v : new Date(v);
  return isNaN(d) ? '' : Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd');
}

function taskObject_(r, projectNames) {
  const projectId = String(r[15] || '');
  return {
    id: String(r[0]),
    title: String(r[1] || ''),
    description: String(r[2] || ''),
    status: String(r[3] || ''),
    priority: String(r[4] || ''),
    assignee: String(r[5] || ''),
    start: dateInput_(r[6]),
    due: dateInput_(r[7]),
    tags: String(r[8] || ''),
    recurrence: String(r[9] || ''),
    archived: r[10] === true,
    eventId: String(r[11] || ''),
    createdAt: dateInput_(r[12]),
    updatedAt: dateInput_(r[13]),
    project: projectNames[projectId] || String(r[14] || ''),
    projectId: projectId
  };
}

function rowsToTasks_(projects) {
  projects = projects || allProjects_();
  const v = sheet_(APP.TASKS).getDataRange().getValues();
  const projectNames = {};
  projects.forEach(p => { projectNames[p.id] = p.name; });
  return v.slice(1).filter(r => r[0]).map(r => taskObject_(r, projectNames));
}

function listTasks_(user, p) {
  const projects = allProjects_();
  let tasks = rowsToTasks_(projects);
  if (p.onlyArchived) tasks = tasks.filter(t => t.archived);
  else if (!p.includeArchived) tasks = tasks.filter(t => !t.archived);

  if (p.search) {
    const q = String(p.search).toLowerCase();
    tasks = tasks.filter(t => [t.title, t.description, t.assignee, t.tags].join(' ').toLowerCase().includes(q));
  }
  if (p.status && p.status !== 'all') tasks = tasks.filter(t => t.status === p.status);
  if (p.assignee && p.assignee !== 'all') tasks = tasks.filter(t => t.assignee === p.assignee);

  return {
    tasks: tasks,
    users: listUsers_().map(u => ({ email: u.email, name: u.name, role: u.role, active: u.active })),
    projects: projects,
    user: user
  };
}

function findTaskRecord_(id) {
  const s = sheet_(APP.TASKS);
  const lastRow = s.getLastRow();
  if (lastRow < 2) return null;
  const cell = s.getRange(2, 1, lastRow - 1, 1)
    .createTextFinder(String(id || ''))
    .matchEntireCell(true)
    .findNext();
  if (!cell) return null;
  const index = cell.getRow();
  return {
    sheet: s,
    index: index,
    row: s.getRange(index, 1, 1, APP.HEADERS.length).getValues()[0]
  };
}

function saveTask_(user, t) {
  if (!can_(user, 'createTask')) {
    throw new Error('Tài khoản chỉ xem không có quyền tạo hoặc sửa task.');
  }

  const projects = allProjects_();
  const s = sheet_(APP.TASKS);
  const requestedId = String(t.id || '');
  const id = requestedId || Utilities.getUuid();
  const now = new Date();

  if (!String(t.title || '').trim()) throw new Error('Tên task không được để trống.');

  const oldRecord = requestedId ? findTaskRecord_(requestedId) : null;
  const old = oldRecord ? oldRecord.row : null;
  const projectIdRequested = String(t.projectId || '').trim();
  const projectNameRequested = String(t.project || '').trim();
  let project = projectIdRequested
    ? projects.find(p => p.id === projectIdRequested)
    : null;
  if (projectIdRequested && !project) throw new Error('Dự án đã chọn không tồn tại.');
  if (!project && projectNameRequested) {
    project = projects.find(p => p.name.toLowerCase() === projectNameRequested.toLowerCase());
  }
  if (projectNameRequested && !project) throw new Error('Dự án đã chọn không tồn tại.');
  if (project && project.status !== 'active' && (!old || String(old[15] || '') !== project.id)) {
    throw new Error('Không thể giao task mới vào dự án đã lưu trữ.');
  }

  if (old && !can_(user, 'manageAllTasks') && old[5] && String(old[5]).toLowerCase() !== user.email) {
    throw new Error('Bạn chỉ có thể sửa task được giao cho mình.');
  }

  const requestedAssignee = String(t.assignee || '').trim().toLowerCase();
  if (!can_(user, 'assignTask') && requestedAssignee && requestedAssignee !== user.email) {
    throw new Error('Bạn không có quyền giao task cho người khác.');
  }

  const assignee = can_(user, 'assignTask') ? String(t.assignee || user.email) : user.email;
  const row = [
    id,
    String(t.title).trim(),
    String(t.description || ''),
    t.status || 'Chưa bắt đầu',
    t.priority || 'Trung bình',
    assignee,
    t.start || '',
    t.due || '',
    String(t.tags || ''),
    t.recurrence || '',
    old ? old[10] === true : false,
    old ? old[11] || '' : '',
    old ? old[12] : now,
    now,
    project ? project.name : '',
    project ? project.id : ''
  ];

  if (oldRecord) s.getRange(oldRecord.index, 1, 1, APP.HEADERS.length).setValues([row]);
  else s.appendRow(row);

  const changes = [];
  if (!old) {
    changes.push(['Task', '', String(t.title).trim()]);
    if (row[5]) changes.push(['Assignee', '', row[5]]);
  } else {
    [
      ['Title', 1], ['Description', 2], ['Status', 3], ['Priority', 4],
      ['Assignee', 5], ['Start date', 6], ['Due date', 7], ['Tags', 8],
      ['Recurrence', 9], ['Project', 14]
    ].forEach(function (field) {
      const before = field[1] === 6 || field[1] === 7
        ? (dateInput_(old[field[1]]) || String(old[field[1]] || ''))
        : String(old[field[1]] || '');
      const after = field[1] === 6 || field[1] === 7
        ? (dateInput_(row[field[1]]) || String(row[field[1]] || ''))
        : String(row[field[1]] || '');
      if (before !== after) changes.push([field[0], before, after]);
    });
  }
  if (changes.length) logTaskChanges_(id, user, changes);

  let nextTask = null;
  if (t.recurrence && t.recurrence !== 'Không lặp' && (!old || (old[3] !== 'Hoàn thành' && row[3] === 'Hoàn thành'))) {
    nextTask = createNextOccurrence_(row);
  }

  const projectNames = {};
  if (project) projectNames[project.id] = project.name;
  return { ok: true, id: id, task: taskObject_(row, projectNames), nextTask: nextTask };
}

function createNextOccurrence_(r) {
  const base = r[7] || r[6];
  if (!base) return;

  const d = new Date(base + 'T12:00:00');
  if (isNaN(d)) return;

  if (r[9] === 'Hàng ngày') d.setDate(d.getDate() + 1);
  else if (r[9] === 'Hàng tuần') d.setDate(d.getDate() + 7);
  else if (r[9] === 'Hàng tháng') d.setMonth(d.getMonth() + 1);
  else return;

  const offset = (r[7] && r[6])
    ? new Date(r[7] + 'T12:00:00') - new Date(r[6] + 'T12:00:00')
    : 0;
  const start = new Date(d.getTime() - offset);

  const nextRow = [
    Utilities.getUuid(), r[1], r[2], 'Chưa bắt đầu', r[4], r[5],
    dateInput_(start), dateInput_(d), r[8], r[9], false, '',
    new Date(), new Date(), r[14] || '', r[15] || ''
  ];
  sheet_(APP.TASKS).appendRow(nextRow);
  const projects = {};
  if (nextRow[15]) projects[nextRow[15]] = nextRow[14];
  return taskObject_(nextRow, projects);
}

function archiveTask_(user, id, archived) {
  if (!can_(user, 'createTask')) {
    throw new Error('Tài khoản chỉ xem không có quyền lưu trữ hoặc khôi phục task.');
  }

  const task = findTaskRecord_(id);
  if (!task) throw new Error('Không tìm thấy task.');
  if (!can_(user, 'manageAllTasks') && task.row[5] && String(task.row[5]).toLowerCase() !== user.email) {
    throw new Error('Bạn không có quyền.');
  }
  const wasArchived = task.row[10] === true;
  if (wasArchived === archived) return { ok: true, id: String(id), archived: archived };
  task.sheet.getRange(task.index, 11).setValue(archived);
  logTaskChange_(String(id), user, 'Archived', wasArchived ? 'Yes' : 'No', archived ? 'Yes' : 'No');
  return { ok: true, id: String(id), archived: archived };
}

function deleteTask_(user, id) {
  requireAdmin_(user);
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);

  try {
    const task = findTaskRecord_(id);
    if (!task) throw new Error('Không tìm thấy task.');

    const cs = commentsSheet_();
    const cv = cs.getDataRange().getValues();
    for (let j = cv.length - 1; j >= 1; j--) {
      if (String(cv[j][0]) === String(id)) cs.deleteRow(j + 1);
    }

    const ks = checklistSheet_();
    const kv = ks.getDataRange().getValues();
    for (let j = kv.length - 1; j >= 1; j--) {
      if (String(kv[j][0]) === String(id)) ks.deleteRow(j + 1);
    }

    task.sheet.deleteRow(task.index);
    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}

function taskRow_(id) {
  const task = findTaskRecord_(id);
  if (!task) throw new Error('Không tìm thấy task.');
  return task;
}

function assertTaskEditable_(user, id) {
  if (!can_(user, 'createTask')) {
    throw new Error('Tài khoản chỉ xem không có quyền chỉnh sửa checklist.');
  }
  const task = taskRow_(id);
  if (!can_(user, 'manageAllTasks') && task.row[5] && String(task.row[5]).toLowerCase() !== user.email) {
    throw new Error('Bạn chỉ có thể cập nhật checklist của task được giao cho mình.');
  }
  return task;
}


/* ============================================================================
 * 6. LỊCH SỬ THAY ĐỔI TASK
 * ========================================================================== */

function historySheet_() {
  const ss = db_();
  let s = ss.getSheetByName(APP.HISTORY);
  if (!s) {
    s = ss.insertSheet(APP.HISTORY);
    s.appendRow(['TaskID', 'Timestamp', 'ActorEmail', 'Field', 'OldValue', 'NewValue']);
    s.setFrozenRows(1);
  }
  return s;
}

function logTaskChange_(id, user, field, oldValue, newValue) {
  logTaskChanges_(id, user, [[field, oldValue, newValue]]);
}

function logTaskChanges_(id, user, changes) {
  const rows = changes.map(change => [
    String(id), new Date(), user.email,
    String(change[0]), String(change[1] || ''), String(change[2] || '')
  ]);
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const s = historySheet_();
    const start = s.getLastRow() + 1;
    s.getRange(start, 1, rows.length, 6).setValues(rows);
  } finally {
    lock.releaseLock();
  }
}

function taskHistory_(user, id) {
  if (!id) throw new Error('Thiếu mã task.');
  const rows = historySheet_().getDataRange().getValues().slice(1)
    .filter(r => String(r[0]) === String(id))
    .slice(-100)
    .reverse();

  return {
    history: rows.map(r => ({
      timestamp: r[1] instanceof Date
        ? Utilities.formatDate(r[1], Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm')
        : String(r[1]),
      actor: r[2],
      field: r[3],
      oldValue: String(r[4] || ''),
      newValue: String(r[5] || '')
    }))
  };
}


/* ============================================================================
 * 7. BÌNH LUẬN TRONG TASK
 * ========================================================================== */

function commentsSheet_() {
  const ss = db_();
  let s = ss.getSheetByName(APP.COMMENTS);
  if (!s) {
    s = ss.insertSheet(APP.COMMENTS);
    s.appendRow(['TaskID', 'Timestamp', 'ActorEmail', 'ActorName', 'Comment']);
    s.setFrozenRows(1);
  }
  return s;
}

function taskComments_(user, id) {
  if (!id) throw new Error('Thiếu mã task.');
  const exists = sheet_(APP.TASKS).getDataRange().getValues()
    .some((r, i) => i > 0 && String(r[0]) === String(id));
  if (!exists) throw new Error('Không tìm thấy task.');

  const rows = commentsSheet_().getDataRange().getValues().slice(1)
    .filter(r => String(r[0]) === String(id));

  return {
    comments: rows.map(r => ({
      timestamp: r[1] instanceof Date
        ? Utilities.formatDate(r[1], Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm')
        : String(r[1] || ''),
      actorEmail: String(r[2] || ''),
      actorName: String(r[3] || ''),
      text: String(r[4] || '')
    }))
  };
}

function chatSheet_() {
  const ss = db_();
  let s = ss.getSheetByName(APP.CHAT);
  if (!s) {
    const lock = LockService.getScriptLock();
    lock.waitLock(30000);
    try {
      s = ss.getSheetByName(APP.CHAT);
      if (!s) {
        s = ss.insertSheet(APP.CHAT);
        s.appendRow([
          'ID', 'SenderEmail', 'SenderName', 'Text', 'AttachmentFileId',
          'AttachmentName', 'AttachmentMimeType', 'AttachmentSize', 'CreatedAt'
        ]);
        s.setFrozenRows(1);
      }
    } finally {
      lock.releaseLock();
    }
  }
  return s;
}

function chatReactionSheet_() {
  const ss = db_();
  let s = ss.getSheetByName(APP.CHAT_REACTIONS);
  if (!s) {
    const lock = LockService.getScriptLock();
    lock.waitLock(30000);
    try {
      s = ss.getSheetByName(APP.CHAT_REACTIONS);
      if (!s) {
        s = ss.insertSheet(APP.CHAT_REACTIONS);
        s.appendRow(['Key', 'MessageID', 'UserEmail', 'Emoji', 'EventSequence', 'UpdatedAt']);
        s.setFrozenRows(1);
      }
    } finally {
      lock.releaseLock();
    }
  }
  return s;
}

function chatReactionEventsSheet_() {
  const ss = db_();
  let s = ss.getSheetByName(APP.CHAT_REACTION_EVENTS);
  if (!s) {
    const lock = LockService.getScriptLock();
    lock.waitLock(30000);
    try {
      s = ss.getSheetByName(APP.CHAT_REACTION_EVENTS);
      if (!s) {
        s = ss.insertSheet(APP.CHAT_REACTION_EVENTS);
        s.appendRow(['MessageID', 'UserEmail', 'PreviousEmoji', 'Emoji', 'UpdatedAt']);
        s.setFrozenRows(1);
      }
    } finally {
      lock.releaseLock();
    }
  }
  return s;
}

function chatReactionSummary_(messageIds) {
  const wanted = {};
  messageIds.forEach(id => { if (id) wanted[id] = true; });
  if (!Object.keys(wanted).length) return {};

  const rows = chatReactionSheet_().getDataRange().getValues();
  const userStates = {};
  rows.slice(1).forEach(function (row) {
    const messageId = String(row[1] || '');
    if (!wanted[messageId]) return;
    if (!userStates[messageId]) userStates[messageId] = {};
    userStates[messageId][String(row[2] || '').toLowerCase()] = {
      emoji: String(row[3] || ''),
      sequence: Number(row[4]) || 0
    };
  });

  const summaries = {};
  messageIds.forEach(function (id) {
    if (!id) return;
    const states = userStates[id] || {};
    const counts = {};
    Object.keys(states).forEach(function (email) {
      const emoji = states[email].emoji;
      if (emoji) counts[emoji] = (counts[emoji] || 0) + 1;
    });
    summaries[id] = {
      reactionState: states,
      reactions: CHAT_REACTION_EMOJIS.filter(emoji => counts[emoji])
        .map(emoji => ({ emoji: emoji, count: counts[emoji] }))
    };
  });
  return summaries;
}

function chatReactionEventObject_(row, sequence) {
  return {
    sequence: sequence,
    messageId: String(row[0] || ''),
    userEmail: String(row[1] || '').toLowerCase(),
    previousEmoji: String(row[2] || ''),
    emoji: String(row[3] || '')
  };
}

function chatAttachmentMime_(filename) {
  const ext = String(filename || '').toLowerCase().match(/\.([a-z0-9]+)$/);
  if (!ext) return '';
  const types = {
    jpg: 'image/jpeg',
    jpeg: 'image/jpeg',
    png: 'image/png',
    gif: 'image/gif',
    webp: 'image/webp',
    pdf: 'application/pdf',
    doc: 'application/msword',
    docx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    xls: 'application/vnd.ms-excel',
    xlsx: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    ppt: 'application/vnd.ms-powerpoint',
    pptx: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
    txt: 'text/plain',
    csv: 'text/csv'
  };
  return types[ext[1]] || '';
}

function chatAttachmentFolder_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('CHAT_ATTACHMENTS_FOLDER_ID');
  if (id) return DriveApp.getFolderById(id);
  const folder = DriveApp.createFolder('TaskFlow Chat Attachments');
  props.setProperty('CHAT_ATTACHMENTS_FOLDER_ID', folder.getId());
  return folder;
}

function chatPresenceKey_(email) {
  return 'chat_presence:' + String(email || '').toLowerCase();
}

function chatReadKey_(email) {
  const digest = Utilities.base64EncodeWebSafe(
    Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(email || '').toLowerCase())
  ).replace(/=+$/, '');
  return 'CHAT_READ_' + digest;
}

function chatMessageObject_(row, sequence) {
  return {
    sequence: sequence,
    id: String(row[0] || ''),
    senderEmail: String(row[1] || ''),
    senderName: String(row[2] || ''),
    text: String(row[3] || ''),
    attachmentId: String(row[4] || ''),
    attachmentName: String(row[5] || ''),
    attachmentMimeType: String(row[6] || ''),
    reactionState: {},
    reactions: [],
    createdAt: row[8] instanceof Date
      ? Utilities.formatDate(row[8], Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm')
      : String(row[8] || '')
  };
}

function chatMessages_(user, payload) {
  const now = Date.now();
  const cache = CacheService.getScriptCache();
  cache.put(chatPresenceKey_(user.email), String(now), 90);

  const s = chatSheet_();
  const lastRow = s.getLastRow();
  const cursor = Math.max(0, lastRow - 1);
  const initial = payload.initial === true;
  const before = Math.max(0, Number(payload.before) || 0);
  const after = Math.max(0, Number(payload.after) || 0);
  let startSequence;
  let endSequence;

  if (initial) {
    endSequence = cursor;
    startSequence = Math.max(1, endSequence - 49);
  } else if (before) {
    endSequence = Math.min(cursor, before - 1);
    startSequence = Math.max(1, endSequence - 49);
  } else {
    startSequence = Math.max(after + 1, cursor - 99);
    endSequence = cursor;
  }

  const messages = [];
  if (endSequence >= startSequence && startSequence > 0) {
    const rows = s.getRange(startSequence + 1, 1, endSequence - startSequence + 1, 9).getValues();
    rows.forEach(function (row, index) {
      messages.push(chatMessageObject_(row, startSequence + index));
    });
  }

  const reactionEventsSheet = chatReactionEventsSheet_();
  const reactionHead = Math.max(0, reactionEventsSheet.getLastRow() - 1);
  const requestedReactionCursor = Math.floor(Math.max(0, Number(payload.reactionAfter) || 0));
  const reactionAfter = initial
    ? reactionHead
    : Math.min(requestedReactionCursor, reactionHead);
  let reactionCursor = reactionAfter;
  const reactionEvents = [];
  if (!initial && reactionAfter < reactionHead) {
    const firstRow = reactionAfter + 2;
    const eventCount = Math.min(CHAT_REACTION_EVENT_BATCH_SIZE, reactionHead - reactionAfter);
    const rows = reactionEventsSheet.getRange(firstRow, 1, eventCount, 5).getValues();
    rows.forEach(function (row, index) {
      reactionEvents.push(chatReactionEventObject_(row, reactionAfter + index + 1));
    });
    reactionCursor += rows.length;
  }
  const reactionSummaries = chatReactionSummary_(messages.map(message => message.id));
  messages.forEach(function (message) {
    const summary = reactionSummaries[message.id] || { reactionState: {}, reactions: [] };
    message.reactionState = summary.reactionState;
    message.reactions = summary.reactions;
  });

  const props = PropertiesService.getScriptProperties();
  const chatDataVersion = Number(props.getProperty('CHAT_DATA_VERSION')) || 0;
  const readKey = chatReadKey_(user.email);
  let lastRead = Math.max(0, Number(props.getProperty(readKey)) || 0);
  const markRead = payload.markRead === true;
  if (markRead) {
    if (cursor > lastRead) props.setProperty(readKey, String(cursor));
    lastRead = cursor;
  }

  let unreadCount = 0;
  if (!markRead && lastRead < cursor) {
    const unreadStart = lastRead + 2;
    const count = cursor - lastRead;
    if (count > 0) {
      const senders = s.getRange(unreadStart, 2, count, 1).getValues();
      unreadCount = senders.filter(r => String(r[0] || '').toLowerCase() !== user.email).length;
    }
  }

  const users = sheet_(APP.USERS).getDataRange().getValues().slice(1)
    .filter(r => r[0] && r[5] === true)
    .map(function (r) {
      const email = String(r[0]).toLowerCase();
      const seen = Number(cache.get(chatPresenceKey_(email)) || 0);
      return {
        email: email,
        name: String(r[1] || ''),
        role: normalizeRole_(r[4]),
        online: !!seen && now - seen < 90000
      };
    });

  return {
    messages: messages,
    cursor: cursor,
    chatDataVersion: chatDataVersion,
    reactionCursor: reactionCursor,
    reactionHead: reactionHead,
    reactionEvents: reactionEvents,
    hasOlder: messages.length > 0 && messages[0].sequence > 1,
    unreadCount: unreadCount,
    users: users
  };
}

function sendChatMessage_(user, payload) {
  const text = String(payload.text || '').trim();
  const file = payload.file || null;
  if (text.length > 4000) throw new Error('Tin nhắn không được dài quá 4.000 ký tự.');
  if (!text && !file) throw new Error('Nhập tin nhắn hoặc chọn tệp đính kèm.');

  let attachmentName = '';
  let attachmentMimeType = '';
  let attachmentBytes = null;
  if (file) {
    attachmentName = String(file.name || '').replace(/[\\\/\u0000-\u001f\u007f]/g, '_').trim().slice(0, 150);
    attachmentMimeType = chatAttachmentMime_(attachmentName);
    const encoded = String(file.base64 || '');
    if (!attachmentName || !attachmentMimeType) {
      throw new Error('Chỉ hỗ trợ ảnh, PDF, tài liệu Office, TXT và CSV.');
    }
    if (!encoded || encoded.length > 6990508) {
      throw new Error('Tệp đính kèm không được lớn hơn 5 MB.');
    }
    attachmentBytes = Utilities.base64Decode(encoded);
    if (!attachmentBytes.length || attachmentBytes.length > 5 * 1024 * 1024) {
      throw new Error('Tệp đính kèm không được lớn hơn 5 MB.');
    }
  }

  const s = chatSheet_();
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  let attachmentId = '';
  try {
    if (file) {
      const blob = Utilities.newBlob(attachmentBytes, attachmentMimeType, attachmentName);
      attachmentId = chatAttachmentFolder_().createFile(blob).getId();
    }

    const row = s.getLastRow() + 1;
    const createdAt = new Date();
    const values = [
      Utilities.getUuid(), user.email, user.name, text, attachmentId,
      attachmentName, attachmentMimeType, attachmentBytes ? attachmentBytes.length : 0, createdAt
    ];
    s.getRange(row, 2, 1, 7).setNumberFormat('@');
    s.getRange(row, 1, 1, 9).setValues([values]);
    return { ok: true, cursor: row - 1, message: chatMessageObject_(values, row - 1) };
  } catch (e) {
    if (attachmentId) DriveApp.getFileById(attachmentId).setTrashed(true);
    throw e;
  } finally {
    lock.releaseLock();
  }
}

function toggleChatReaction_(user, payload) {
  const messageId = String(payload.messageId || '').trim();
  const emoji = String(payload.emoji || '');
  if (!messageId) throw new Error('Thiếu mã tin nhắn.');
  if (CHAT_REACTION_EMOJIS.indexOf(emoji) < 0) throw new Error('Biểu cảm không được hỗ trợ.');

  const messages = chatSheet_();
  const reactions = chatReactionSheet_();
  const events = chatReactionEventsSheet_();
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const messageLastRow = messages.getLastRow();
    const messageCell = messageLastRow > 1
      ? messages.getRange(2, 1, messageLastRow - 1, 1)
          .createTextFinder(messageId).matchEntireCell(true).findNext()
      : null;
    if (!messageCell) throw new Error('Không tìm thấy tin nhắn.');

    const userEmail = String(user.email || '').toLowerCase();
    const key = messageId + '|' + userEmail;
    const reactionLastRow = reactions.getLastRow();
    const reactionCell = reactionLastRow > 1
      ? reactions.getRange(2, 1, reactionLastRow - 1, 1)
          .createTextFinder(key).matchEntireCell(true).findNext()
      : null;
    const stateRow = reactionCell ? reactionCell.getRow() : reactions.getLastRow() + 1;
    const previousState = reactionCell
      ? reactions.getRange(stateRow, 1, 1, 6).getValues()[0]
      : null;
    const previousEmoji = previousState ? String(previousState[3] || '') : '';
    const nextEmoji = previousEmoji === emoji ? '' : emoji;
    const eventRow = events.getLastRow() + 1;
    const sequence = eventRow - 1;
    const updatedAt = new Date();
    const stateValues = [key, messageId, userEmail, nextEmoji, sequence, updatedAt];
    let stateWritten = false;

    try {
      reactions.getRange(stateRow, 1, 1, 4).setNumberFormat('@');
      reactions.getRange(stateRow, 1, 1, 6).setValues([stateValues]);
      stateWritten = true;
      events.getRange(eventRow, 1, 1, 4).setNumberFormat('@');
      events.getRange(eventRow, 1, 1, 5).setValues([[
        messageId, userEmail, previousEmoji, nextEmoji, updatedAt
      ]]);
    } catch (e) {
      if (stateWritten) {
        if (previousState) reactions.getRange(stateRow, 1, 1, 6).setValues([previousState]);
        else reactions.deleteRow(stateRow);
      }
      throw e;
    }

    return {
      ok: true,
      event: {
        sequence: sequence,
        messageId: messageId,
        userEmail: userEmail,
        previousEmoji: previousEmoji,
        emoji: nextEmoji
      },
      reactionCursor: sequence
    };
  } finally {
    lock.releaseLock();
  }
}

function chatAttachment_(user, payload) {
  const id = String(payload.id || '');
  if (!id) throw new Error('Thiếu mã tệp đính kèm.');
  const rows = chatSheet_().getDataRange().getValues();
  const message = rows.slice(1).find(r => String(r[4] || '') === id);
  if (!message) throw new Error('Không tìm thấy tệp đính kèm.');

  const file = DriveApp.getFileById(id);
  if (file.getSize() > 5 * 1024 * 1024) throw new Error('Tệp đính kèm vượt quá giới hạn tải xuống.');
  return {
    name: String(message[5] || file.getName()),
    mimeType: String(message[6] || 'application/octet-stream'),
    base64: Utilities.base64Encode(file.getBlob().getBytes())
  };
}

function addTaskComment_(user, payload) {
  if (!can_(user, 'commentTask')) {
    throw new Error('Tài khoản chỉ xem không có quyền bình luận.');
  }

  const id = String(payload.id || '');
  const text = String(payload.text || '').trim();
  if (!id) throw new Error('Thiếu mã task.');
  if (!text) throw new Error('Hãy nhập nội dung bình luận.');
  if (text.length > 2000) throw new Error('Bình luận không được dài quá 2.000 ký tự.');

  const taskExists = sheet_(APP.TASKS).getDataRange().getValues()
    .some((r, i) => i > 0 && String(r[0]) === id);
  if (!taskExists) throw new Error('Không tìm thấy task.');

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const props = PropertiesService.getScriptProperties();
    if (!props.getProperty('COMMENT_NOTIFICATIONS_START')) {
      props.setProperty('COMMENT_NOTIFICATIONS_START', String(Date.now() - 1));
    }
    const cs = commentsSheet_();
    const row = cs.getLastRow() + 1;
    cs.getRange(row, 5).setNumberFormat('@');
    cs.getRange(row, 1, 1, 5).setValues([[id, new Date(), user.email, user.name, text]]);
  } finally {
    lock.releaseLock();
  }
  return taskComments_(user, id);
}


/* ============================================================================
 * 8. CHECKLIST (CÁC BƯỚC CẦN LÀM)
 * ========================================================================== */

function checklistSheet_() {
  const ss = db_();
  let s = ss.getSheetByName(APP.CHECKLIST);
  if (!s) {
    s = ss.insertSheet(APP.CHECKLIST);
    s.appendRow(['TaskID', 'ItemID', 'Text', 'Done', 'CreatedAt', 'UpdatedAt', 'CreatedBy']);
    s.setFrozenRows(1);
  }
  return s;
}

function taskChecklist_(user, id) {
  if (!id) throw new Error('Thiếu mã task.');
  taskRow_(id);

  const rows = checklistSheet_().getDataRange().getValues().slice(1)
    .filter(r => String(r[0]) === String(id));

  return {
    items: rows.map(r => ({
      id: String(r[1]),
      text: String(r[2] || ''),
      done: r[3] === true,
      createdAt: r[4] instanceof Date
        ? Utilities.formatDate(r[4], Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm')
        : String(r[4] || ''),
      createdBy: String(r[6] || '')
    }))
  };
}

function addChecklistItem_(user, payload) {
  const id = String(payload.id || '');
  const text = String(payload.text || '').trim();
  if (!id) throw new Error('Thiếu mã task.');
  if (!text) throw new Error('Hãy nhập tên bước cần làm.');
  if (text.length > 200) throw new Error('Tên bước không được dài quá 200 ký tự.');

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    assertTaskEditable_(user, id);
    const s = checklistSheet_();
    const row = s.getLastRow() + 1;
    s.getRange(row, 3).setNumberFormat('@');
    s.getRange(row, 1, 1, 7).setValues([[id, Utilities.getUuid(), text, false, new Date(), new Date(), user.email]]);
  } finally {
    lock.releaseLock();
  }
  return taskChecklist_(user, id);
}

function setChecklistItem_(user, payload) {
  const id = String(payload.id || '');
  const itemId = String(payload.itemId || '');
  if (!id || !itemId) throw new Error('Thiếu mã task hoặc bước checklist.');

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    assertTaskEditable_(user, id);
    const s = checklistSheet_();
    const rows = s.getDataRange().getValues();
    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][0]) === id && String(rows[i][1]) === itemId) {
        s.getRange(i + 1, 4, 1, 3).setValues([[!!payload.done, rows[i][4], new Date()]]);
        return taskChecklist_(user, id);
      }
    }
    throw new Error('Không tìm thấy bước checklist.');
  } finally {
    lock.releaseLock();
  }
}

function deleteChecklistItem_(user, payload) {
  const id = String(payload.id || '');
  const itemId = String(payload.itemId || '');
  if (!id || !itemId) throw new Error('Thiếu mã task hoặc bước checklist.');

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    assertTaskEditable_(user, id);
    const s = checklistSheet_();
    const rows = s.getDataRange().getValues();
    for (let i = rows.length - 1; i >= 1; i--) {
      if (String(rows[i][0]) === id && String(rows[i][1]) === itemId) {
        s.deleteRow(i + 1);
        return taskChecklist_(user, id);
      }
    }
    throw new Error('Không tìm thấy bước checklist.');
  } finally {
    lock.releaseLock();
  }
}


/* ============================================================================
 * 9. THÔNG BÁO & BÁO CÁO
 * ========================================================================== */

function report_(user, p) {
  const tasks = rowsToTasks_().filter(t => !t.archived);
  const byStatus = {};
  const byMember = {};

  tasks.forEach(t => {
    byStatus[t.status] = (byStatus[t.status] || 0) + 1;
    const k = t.assignee || 'Chưa giao';
    byMember[k] = (byMember[k] || 0) + 1;
  });

  return {
    total: tasks.length,
    done: byStatus['Hoàn thành'] || 0,
    overdue: tasks.filter(t => t.due && t.due < dateInput_(new Date()) && t.status !== 'Hoàn thành').length,
    byStatus: byStatus,
    byMember: byMember
  };
}

function notifications_(user) {
  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty('COMMENT_NOTIFICATIONS_START')) {
    props.setProperty('COMMENT_NOTIFICATIONS_START', String(Date.now()));
  }
  const notificationStart = Number(props.getProperty('COMMENT_NOTIFICATIONS_START') || 0);

  const allTasks = rowsToTasks_();
  const taskById = {};
  allTasks.forEach(t => { taskById[t.id] = t; });

  const today = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  const todayMs = Date.parse(today + 'T00:00:00Z');
  const tasks = allTasks.filter(t =>
    !t.archived &&
    t.status !== 'Hoàn thành' &&
    (can_(user, 'manageAllTasks') || String(t.assignee).toLowerCase() === user.email)
  );

  const items = [];

  // 1. Thông báo quá hạn / sắp đến hạn
  tasks.forEach(t => {
    if (!t.due) return;
    const days = Math.round((Date.parse(t.due + 'T00:00:00Z') - todayMs) / 86400000);
    if (days < 0) {
      items.push({
        key: 'late:' + t.id + ':' + t.due,
        type: 'overdue',
        title: t.title,
        message: 'Task đã quá hạn ' + Math.abs(days) + ' ngày',
        date: t.due,
        taskId: t.id
      });
    } else if (days <= 3) {
      items.push({
        key: 'due:' + t.id + ':' + t.due,
        type: 'due',
        title: t.title,
        message: days === 0 ? 'Task đến hạn hôm nay' : 'Còn ' + days + ' ngày đến hạn',
        date: t.due,
        taskId: t.id
      });
    }
  });

  // 2. Thông báo được giao task mới trong 7 ngày gần đây
  const hs = historySheet_().getDataRange().getValues();
  const cutoff = Date.now() - 7 * 86400000;
  hs.slice(1).forEach(r => {
    if (String(r[3]) !== 'Assignee' || String(r[5]).toLowerCase() !== user.email) return;
    const stamp = r[1] instanceof Date ? r[1].getTime() : Date.parse(r[1]);
    if (!stamp || stamp < cutoff) return;
    const t = taskById[String(r[0])];
    if (!t || t.archived) return;
    items.push({
      key: 'assigned:' + t.id + ':' + stamp,
      type: 'assigned',
      title: t.title,
      message: 'Task mới được giao cho bạn',
      date: Utilities.formatDate(new Date(stamp), Session.getScriptTimeZone(), 'yyyy-MM-dd'),
      taskId: t.id,
      createdAt: stamp
    });
  });

  // 3. Thông báo bình luận mới
  const commentCutoff = Math.max(Date.now() - 30 * 86400000, notificationStart);
  const commentRows = commentsSheet_().getDataRange().getValues().slice(1);
  commentRows.forEach(r => {
    const taskId = String(r[0] || '');
    const t = taskById[taskId];
    const stamp = r[1] instanceof Date ? r[1].getTime() : Date.parse(r[1]);
    if (!t || !stamp || stamp < commentCutoff) return;

    const actorEmail = String(r[2] || '');
    const actorName = String(r[3] || actorEmail || 'Thành viên');
    const text = String(r[4] || '');
    const digest = Utilities.base64EncodeWebSafe(
      Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, [taskId, stamp, actorEmail, text].join('|'))
    ).replace(/=+$/, '').slice(0, 24);
    const excerpt = text.length > 120 ? text.slice(0, 120) + '…' : text;

    items.push({
      key: 'comment:' + digest,
      type: 'comment',
      title: t.title,
      message: actorName + ' đã bình luận: ' + excerpt,
      date: Utilities.formatDate(new Date(stamp), Session.getScriptTimeZone(), 'yyyy-MM-dd'),
      taskId: taskId,
      createdAt: stamp
    });
  });

  items.sort((a, b) => (b.createdAt || Date.parse(b.date + 'T00:00:00')) - (a.createdAt || Date.parse(a.date + 'T00:00:00')));
  return { notifications: items.slice(0, 100) };
}


/* ============================================================================
 * 10. SAO LƯU & KHÔI PHỤC DỮ LIỆU JSON
 * ========================================================================== */

function backupTimestamp_(value) {
  return value instanceof Date ? value.toISOString() : String(value || '');
}

function backupChatData_(snapshot) {
  const rows = snapshot.chat.slice(1).filter(row => row[0]);
  if (rows.length > 100000) throw new Error('Chat vượt quá giới hạn 100.000 tin nhắn cho một bản sao lưu.');

  const chat = rows.map(function (row, index) {
    return {
      sequence: index + 1,
      id: String(row[0]),
      senderEmail: String(row[1] || ''),
      senderName: String(row[2] || ''),
      text: String(row[3] || ''),
      attachmentId: String(row[4] || ''),
      attachmentName: String(row[5] || ''),
      attachmentMimeType: String(row[6] || ''),
      attachmentSize: Number(row[7]) || 0,
      createdAt: backupTimestamp_(row[8])
    };
  });

  const attachmentMetadata = Object.create(null);
  chat.forEach(function (message) {
    if (message.attachmentId && !attachmentMetadata[message.attachmentId]) {
      attachmentMetadata[message.attachmentId] = {
        name: message.attachmentName,
        mimeType: message.attachmentMimeType
      };
    }
  });
  const chatAttachments = [];
  const attachmentSizes = Object.create(null);
  let totalAttachmentBytes = 0;
  Object.keys(attachmentMetadata).forEach(function (id) {
    const file = DriveApp.getFileById(id);
    const size = file.getSize();
    if (!size || size > CHAT_BACKUP_MAX_ATTACHMENT_FILE_BYTES) {
      throw new Error('Tệp chat "' + file.getName() + '" rỗng hoặc vượt giới hạn 5 MB.');
    }
    const bytes = file.getBlob().getBytes();
    if (bytes.length !== size) throw new Error('Tệp chat thay đổi trong lúc đang sao lưu.');
    totalAttachmentBytes += bytes.length;
    if (totalAttachmentBytes > CHAT_BACKUP_MAX_ATTACHMENT_BYTES) {
      throw new Error('Tổng dung lượng tệp chat vượt giới hạn 20 MB cho một bản sao lưu.');
    }
    const metadata = attachmentMetadata[id];
    chatAttachments.push({
      id: id,
      name: metadata.name || file.getName(),
      mimeType: metadata.mimeType || file.getMimeType(),
      size: bytes.length,
      base64: Utilities.base64Encode(bytes)
    });
    attachmentSizes[id] = bytes.length;
  });
  chat.forEach(function (message) {
    if (message.attachmentId) message.attachmentSize = attachmentSizes[message.attachmentId];
  });
  if (chatAttachments.length > 10000) {
    throw new Error('Số tệp chat vượt quá giới hạn 10.000 tệp cho một bản sao lưu.');
  }

  const reactionRows = snapshot.reactions.slice(1).filter(row => row[1]);
  if (reactionRows.length > 100000) throw new Error('Reaction vượt quá giới hạn 100.000 trạng thái cho một bản sao lưu.');
  const reactions = reactionRows.map(function (row) {
    return {
      messageId: String(row[1]),
      userEmail: String(row[2] || '').toLowerCase(),
      emoji: String(row[3] || ''),
      eventSequence: Number(row[4]) || 0,
      updatedAt: backupTimestamp_(row[5])
    };
  });
  const eventRows = snapshot.reactionEvents.slice(1).filter(row => row[0]);
  if (eventRows.length > 200000) throw new Error('Lịch sử reaction vượt quá giới hạn 200.000 sự kiện cho một bản sao lưu.');
  const reactionEvents = eventRows.map(function (row, index) {
    return {
      sequence: index + 1,
      messageId: String(row[0]),
      userEmail: String(row[1] || '').toLowerCase(),
      previousEmoji: String(row[2] || ''),
      emoji: String(row[3] || ''),
      updatedAt: backupTimestamp_(row[4])
    };
  });

  return {
    chat: chat,
    chatReactions: reactions,
    chatReactionEvents: reactionEvents,
    chatAttachments: chatAttachments,
    chatAttachmentBytes: totalAttachmentBytes
  };
}

function backupData_(user) {
  requireAdmin_(user);

  const rows = historySheet_().getDataRange().getValues().slice(1).filter(r => r[0]).map(r => ({
    taskId: String(r[0]),
    timestamp: r[1] instanceof Date ? r[1].toISOString() : String(r[1] || ''),
    actor: String(r[2] || ''),
    field: String(r[3] || ''),
    oldValue: String(r[4] || ''),
    newValue: String(r[5] || '')
  }));

  const comments = commentsSheet_().getDataRange().getValues().slice(1).filter(r => r[0]).map(r => ({
    taskId: String(r[0]),
    timestamp: r[1] instanceof Date ? r[1].toISOString() : String(r[1] || ''),
    actorEmail: String(r[2] || ''),
    actorName: String(r[3] || ''),
    text: String(r[4] || '')
  }));

  const checklist = checklistSheet_().getDataRange().getValues().slice(1).filter(r => r[0]).map(r => ({
    taskId: String(r[0]),
    itemId: String(r[1]),
    text: String(r[2] || ''),
    done: r[3] === true,
    createdAt: r[4] instanceof Date ? r[4].toISOString() : String(r[4] || ''),
    updatedAt: r[5] instanceof Date ? r[5].toISOString() : String(r[5] || ''),
    createdBy: String(r[6] || '')
  }));

  const chatSheet = chatSheet_();
  const reactionsSheet = chatReactionSheet_();
  const reactionEventsSheet = chatReactionEventsSheet_();
  const chatLock = LockService.getScriptLock();
  chatLock.waitLock(30000);
  let chatSnapshot;
  try {
    chatSnapshot = {
      chat: chatSheet.getDataRange().getValues(),
      reactions: reactionsSheet.getDataRange().getValues(),
      reactionEvents: reactionEventsSheet.getDataRange().getValues()
    };
  } finally {
    chatLock.releaseLock();
  }
  const chatData = backupChatData_(chatSnapshot);
  return {
    format: 'TaskFlowBackup',
    version: 5,
    createdAt: new Date().toISOString(),
    projects: allProjects_(),
    tasks: rowsToTasks_(),
    history: rows,
    comments: comments,
    checklist: checklist,
    chat: chatData.chat,
    chatReactions: chatData.chatReactions,
    chatReactionEvents: chatData.chatReactionEvents,
    chatAttachments: chatData.chatAttachments,
    chatAttachmentBytes: chatData.chatAttachmentBytes
  };
}

function prepareChatRestore_(data) {
  const messages = data.chat.slice().sort((a, b) =>
    Number(a && a.sequence) - Number(b && b.sequence)
  );
  const messageIds = Object.create(null);
  const messageRows = messages.map(function (message, index) {
    const id = String(message && message.id || '').trim();
    const text = String(message && message.text || '');
    const sequence = Number(message && message.sequence);
    if (!id || sequence !== index + 1 || messageIds[id] || text.length > 4000) {
      throw new Error('Tin nhắn trong file sao lưu không hợp lệ hoặc bị trùng.');
    }
    const createdAt = new Date(String(message.createdAt || ''));
    if (isNaN(createdAt.getTime())) throw new Error('Thời gian tin nhắn trong file sao lưu không hợp lệ.');
    messageIds[id] = true;
    return {
      sequence: sequence,
      id: id,
      senderEmail: String(message.senderEmail || '').trim().toLowerCase(),
      senderName: String(message.senderName || ''),
      text: text,
      oldAttachmentId: String(message.attachmentId || ''),
      attachmentName: String(message.attachmentName || ''),
      attachmentMimeType: String(message.attachmentMimeType || ''),
      attachmentSize: Number(message.attachmentSize) || 0,
      createdAt: createdAt
    };
  });

  const attachmentsById = Object.create(null);
  const attachmentIds = Object.create(null);
  let totalAttachmentBytes = 0;
  data.chatAttachments.forEach(function (attachment) {
    const id = String(attachment && attachment.id || '').trim();
    const name = String(attachment && attachment.name || '')
      .replace(/[\\\/\u0000-\u001f\u007f]/g, '_').trim().slice(0, 150);
    const mimeType = String(attachment && attachment.mimeType || '');
    const encoded = String(attachment && attachment.base64 || '');
    if (!id || attachmentsById[id] || !name || chatAttachmentMime_(name) !== mimeType ||
        !encoded || encoded.length > 6990508 || encoded.length % 4 !== 0 ||
        !/^[A-Za-z0-9+/]*={0,2}$/.test(encoded)) {
      throw new Error('Tệp chat trong file sao lưu không hợp lệ.');
    }
    const bytes = Utilities.base64Decode(encoded);
    if (!bytes.length || bytes.length > CHAT_BACKUP_MAX_ATTACHMENT_FILE_BYTES ||
        Number(attachment.size) !== bytes.length) {
      throw new Error('Kích thước tệp chat trong file sao lưu không hợp lệ.');
    }
    totalAttachmentBytes += bytes.length;
    if (totalAttachmentBytes > CHAT_BACKUP_MAX_ATTACHMENT_BYTES) {
      throw new Error('Tổng dung lượng tệp chat vượt giới hạn 20 MB cho một lần khôi phục.');
    }
    attachmentsById[id] = {
      id: id,
      name: name,
      mimeType: mimeType,
      size: bytes.length,
      bytes: bytes
    };
    attachmentIds[id] = false;
  });

  messageRows.forEach(function (message) {
    if (!message.oldAttachmentId) return;
    if (!attachmentsById[message.oldAttachmentId]) {
      throw new Error('Thiếu nội dung tệp đính kèm của một tin nhắn trong bản sao lưu.');
    }
    if (message.attachmentSize !== attachmentsById[message.oldAttachmentId].size) {
      throw new Error('Kích thước tệp đính kèm không khớp với tin nhắn trong bản sao lưu.');
    }
    attachmentIds[message.oldAttachmentId] = true;
  });
  if (Object.keys(attachmentIds).some(id => !attachmentIds[id])) {
    throw new Error('Bản sao lưu có tệp chat không gắn với tin nhắn nào.');
  }

  const sortedEvents = data.chatReactionEvents.slice()
    .sort((a, b) => Number(a && a.sequence) - Number(b && b.sequence));
  const eventRows = sortedEvents.map(function (event, index) {
    const sequence = Number(event && event.sequence);
    const messageId = String(event && event.messageId || '');
    const userEmail = String(event && event.userEmail || '').trim().toLowerCase();
    const previousEmoji = String(event && event.previousEmoji || '');
    const emoji = String(event && event.emoji || '');
    if (sequence !== index + 1 || !messageIds[messageId] || !userEmail ||
        (previousEmoji && CHAT_REACTION_EMOJIS.indexOf(previousEmoji) < 0) ||
        (emoji && CHAT_REACTION_EMOJIS.indexOf(emoji) < 0)) {
      throw new Error('Lịch sử reaction trong file sao lưu không hợp lệ.');
    }
    return [messageId, userEmail, previousEmoji, emoji, String(event.updatedAt || '')];
  });

  const reactionKeys = Object.create(null);
  const reactionRows = data.chatReactions.map(function (reaction) {
    const messageId = String(reaction && reaction.messageId || '');
    const userEmail = String(reaction && reaction.userEmail || '').trim().toLowerCase();
    const emoji = String(reaction && reaction.emoji || '');
    const sequence = Number(reaction && reaction.eventSequence);
    const key = messageId + '|' + userEmail;
    if (!messageIds[messageId] || !userEmail || reactionKeys[key] ||
        (emoji && CHAT_REACTION_EMOJIS.indexOf(emoji) < 0) ||
        !Number.isInteger(sequence) || sequence < 1 || sequence > eventRows.length) {
      throw new Error('Trạng thái reaction trong file sao lưu không hợp lệ.');
    }
    reactionKeys[key] = true;
    return [key, messageId, userEmail, emoji, sequence, String(reaction.updatedAt || '')];
  });

  return {
    messages: messageRows,
    reactions: reactionRows,
    reactionEvents: eventRows,
    attachments: Object.keys(attachmentsById).map(id => attachmentsById[id])
  };
}

function restoreData_(user, data) {
  requireAdmin_(user);
  ensureProjectSchema_();
  if (
    !data ||
    data.format !== 'TaskFlowBackup' ||
    (data.version !== 1 && data.version !== 2 && data.version !== 3 && data.version !== 4 && data.version !== 5) ||
    !Array.isArray(data.tasks) ||
    !Array.isArray(data.history) ||
    (data.version >= 4 && !Array.isArray(data.projects)) ||
    (data.version === 5 && (
      !Array.isArray(data.chat) ||
      !Array.isArray(data.chatReactions) ||
      !Array.isArray(data.chatReactionEvents) ||
      !Array.isArray(data.chatAttachments)
    ))
  ) {
    throw new Error('File sao lưu không đúng định dạng TaskFlow.');
  }

  if (
    data.tasks.length > 20000 ||
    data.history.length > 100000 ||
    (data.projects && (!Array.isArray(data.projects) || data.projects.length > 20000)) ||
    (data.comments && (!Array.isArray(data.comments) || data.comments.length > 100000)) ||
    (data.checklist && (!Array.isArray(data.checklist) || data.checklist.length > 100000)) ||
    (data.chat && data.chat.length > 100000) ||
    (data.chatReactions && data.chatReactions.length > 100000) ||
    (data.chatReactionEvents && data.chatReactionEvents.length > 200000) ||
    (data.chatAttachments && data.chatAttachments.length > 10000)
  ) {
    throw new Error('File sao lưu vượt quá giới hạn dữ liệu.');
  }

  const projectIds = {};
  const projectNames = {};
  const projects = [];
  if (data.version >= 4) {
    data.projects.forEach(function (p) {
      const projectId = String(p && p.id || '').trim();
      const name = String(p && p.name || '').trim();
      const key = name.toLowerCase();
      if (!projectId || !name || name.length > 100 || projectIds[projectId] || projectNames[key]) {
        throw new Error('Dự án trong file sao lưu không hợp lệ hoặc bị trùng.');
      }
      const status = p.status === 'archived' ? 'archived' : 'active';
      projectIds[projectId] = name;
      projectNames[key] = projectId;
      projects.push([
        projectId, name, String(p.description || '').slice(0, 1000), status,
        String(p.createdAt || ''), String(p.updatedAt || '')
      ]);
    });
  } else {
    data.tasks.forEach(function (t) {
      const name = String(t && t.project || '').trim();
      const key = name.toLowerCase();
      if (name && !projectNames[key]) {
        const projectId = Utilities.getUuid();
        projectNames[key] = projectId;
        projectIds[projectId] = name;
        const now = new Date().toISOString();
        projects.push([projectId, name, '', 'active', now, now]);
      }
    });
  }

  const ids = {};
  const tasks = data.tasks.map(function (t) {
    if (!t || !String(t.id || '').trim() || !String(t.title || '').trim()) {
      throw new Error('Có task thiếu mã hoặc tên. File chưa được khôi phục.');
    }
    const id = String(t.id);
    if (ids[id]) throw new Error('File có mã task bị trùng.');
    ids[id] = true;
    const projectName = String(t.project || '').trim();
    let projectId = String(t.projectId || '');
    if (data.version >= 4 && projectId && !projectIds[projectId]) {
      throw new Error('Task trong file sao lưu tham chiếu đến dự án không tồn tại.');
    }
    if (!projectId && projectName) projectId = projectNames[projectName.toLowerCase()] || '';
    if (projectId && !projectIds[projectId]) {
      throw new Error('Task trong file sao lưu tham chiếu đến dự án không tồn tại.');
    }
    const resolvedProjectName = projectId ? projectIds[projectId] : '';
    return [
      id, String(t.title), String(t.description || ''),
      String(t.status || 'Chưa bắt đầu'), String(t.priority || 'Trung bình'),
      String(t.assignee || ''), String(t.start || ''), String(t.due || ''),
      String(t.tags || ''), String(t.recurrence || ''), !!t.archived,
      String(t.eventId || ''), String(t.createdAt || ''), String(t.updatedAt || ''),
      resolvedProjectName,
      projectId
    ];
  });

  const history = data.history.map(h => [
    String(h.taskId || ''), String(h.timestamp || ''), String(h.actor || ''),
    String(h.field || ''), String(h.oldValue || ''), String(h.newValue || '')
  ]);

  const comments = (data.comments || []).map(function (c) {
    if (!ids[String(c.taskId || '')]) throw new Error('Bình luận trong file sao lưu không khớp task.');
    const text = String(c.text || '');
    if (text.length > 2000) throw new Error('Bình luận trong file sao lưu vượt quá giới hạn.');
    return [String(c.taskId), String(c.timestamp || ''), String(c.actorEmail || ''), String(c.actorName || ''), text];
  });

  const checklist = (data.checklist || []).map(function (k) {
    const taskId = String(k.taskId || '');
    const itemId = String(k.itemId || Utilities.getUuid());
    const text = String(k.text || '');
    if (!ids[taskId]) throw new Error('Checklist trong file sao lưu không khớp task.');
    if (!text || text.length > 200) throw new Error('Bước checklist trong file sao lưu không hợp lệ.');
    return [taskId, itemId, text, !!k.done, String(k.createdAt || ''), String(k.updatedAt || ''), String(k.createdBy || '')];
  });

  const chatRestore = data.version === 5 ? prepareChatRestore_(data) : null;
  const ch = chatRestore ? chatSheet_() : null;
  const crs = chatRestore ? chatReactionSheet_() : null;
  const cres = chatRestore ? chatReactionEventsSheet_() : null;
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  const createdAttachmentIds = [];
  let sheetWriteStarted = false;
  try {
    try {
      const restoredAttachmentIds = Object.create(null);
      if (chatRestore && chatRestore.attachments.length) {
        const folder = chatAttachmentFolder_();
        chatRestore.attachments.forEach(function (attachment) {
          const file = folder.createFile(Utilities.newBlob(
            attachment.bytes, attachment.mimeType, attachment.name
          ));
          restoredAttachmentIds[attachment.id] = file.getId();
          createdAttachmentIds.push(file.getId());
        });
      }

      const ts = sheet_(APP.TASKS);
      const hs = historySheet_();
      const cs = commentsSheet_();
      const ks = checklistSheet_();
      const ps = sheet_(APP.PROJECTS);

      sheetWriteStarted = true;
      if (ts.getLastRow() > 1) ts.getRange(2, 1, ts.getLastRow() - 1, APP.HEADERS.length).clearContent();
      if (tasks.length) ts.getRange(2, 1, tasks.length, APP.HEADERS.length).setValues(tasks);

      if (ps.getLastRow() > 1) ps.getRange(2, 1, ps.getLastRow() - 1, 6).clearContent();
      if (projects.length) ps.getRange(2, 1, projects.length, 6).setValues(projects);

      if (hs.getLastRow() > 1) hs.getRange(2, 1, hs.getLastRow() - 1, 6).clearContent();
      if (history.length) hs.getRange(2, 1, history.length, 6).setValues(history);

      if (cs.getLastRow() > 1) cs.getRange(2, 1, cs.getLastRow() - 1, 5).clearContent();
      if (comments.length) cs.getRange(2, 1, comments.length, 5).setValues(comments);

      if (ks.getLastRow() > 1) ks.getRange(2, 1, ks.getLastRow() - 1, 7).clearContent();
      if (checklist.length) {
        ks.getRange(2, 3, checklist.length, 1).setNumberFormat('@');
        ks.getRange(2, 1, checklist.length, 7).setValues(checklist);
      }

      if (chatRestore) {
        const chatRows = chatRestore.messages.map(function (message) {
          return [
            message.id, message.senderEmail, message.senderName, message.text,
            message.oldAttachmentId ? restoredAttachmentIds[message.oldAttachmentId] : '',
            message.attachmentName, message.attachmentMimeType,
            message.attachmentSize, message.createdAt
          ];
        });
        if (ch.getLastRow() > 1) ch.getRange(2, 1, ch.getLastRow() - 1, 9).clearContent();
        if (chatRows.length) {
          ch.getRange(2, 1, chatRows.length, 7).setNumberFormat('@');
          ch.getRange(2, 1, chatRows.length, 9).setValues(chatRows);
        }

        if (crs.getLastRow() > 1) crs.getRange(2, 1, crs.getLastRow() - 1, 6).clearContent();
        if (chatRestore.reactions.length) {
          crs.getRange(2, 1, chatRestore.reactions.length, 4).setNumberFormat('@');
          crs.getRange(2, 1, chatRestore.reactions.length, 6).setValues(chatRestore.reactions);
        }

        if (cres.getLastRow() > 1) cres.getRange(2, 1, cres.getLastRow() - 1, 5).clearContent();
        if (chatRestore.reactionEvents.length) {
          cres.getRange(2, 1, chatRestore.reactionEvents.length, 4).setNumberFormat('@');
          cres.getRange(2, 1, chatRestore.reactionEvents.length, 5).setValues(chatRestore.reactionEvents);
        }

        const properties = PropertiesService.getScriptProperties();
        const propertyValues = properties.getProperties();
        Object.keys(propertyValues).forEach(function (key) {
          if (key.indexOf('CHAT_READ_') === 0) properties.setProperty(key, String(chatRows.length));
        });
        properties.setProperty(
          'CHAT_DATA_VERSION',
          String((Number(properties.getProperty('CHAT_DATA_VERSION')) || 0) + 1)
        );
      }
    } catch (e) {
      if (!sheetWriteStarted) {
        createdAttachmentIds.forEach(function (id) {
          DriveApp.getFileById(id).setTrashed(true);
        });
      }
      throw e;
    }
  } finally {
    lock.releaseLock();
  }

  return {
    ok: true,
    projectCount: projects.length,
    taskCount: tasks.length,
    commentCount: comments.length,
    checklistCount: checklist.length,
    chatMessageCount: chatRestore ? chatRestore.messages.length : null,
    chatAttachmentCount: chatRestore ? chatRestore.attachments.length : null
  };
}


/* ============================================================================
 * 11. NHẮC HẠN TỰ ĐỘNG QUA EMAIL (TRIGGER HÀNG NGÀY)
 * ========================================================================== */

function reminderConfig_() {
  const p = PropertiesService.getScriptProperties();
  return {
    enabled: p.getProperty('REMINDERS_ENABLED') === 'true',
    daysAhead: Number(p.getProperty('REMINDERS_DAYS_AHEAD') || 1),
    timeZone: Session.getScriptTimeZone()
  };
}

function saveReminderConfig_(user, payload) {
  requireAdmin_(user);
  const props = PropertiesService.getScriptProperties();
  const enabled = !!payload.enabled;
  const days = Number(payload.daysAhead);

  if ([0, 1, 3, 7].indexOf(days) < 0) {
    throw new Error('Chọn thời gian nhắc 0, 1, 3 hoặc 7 ngày trước hạn.');
  }

  props.setProperty('REMINDERS_ENABLED', enabled ? 'true' : 'false');
  props.setProperty('REMINDERS_DAYS_AHEAD', String(days));

  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'sendTaskReminders')
    .forEach(t => ScriptApp.deleteTrigger(t));

  if (enabled) {
    ScriptApp.newTrigger('sendTaskReminders').timeBased().everyDays(1).atHour(8).create();
  }

  return { ok: true, enabled: enabled, daysAhead: days };
}

function sendTaskReminders() {
  const cfg = reminderConfig_();
  if (!cfg.enabled) return { sent: 0 };

  const today = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  const todayUtc = Date.parse(today + 'T00:00:00Z');
  const activeEmails = listUsers_().filter(u => u.active).map(u => String(u.email).toLowerCase());
  const rows = sheet_(APP.TASKS).getDataRange().getValues();
  const props = PropertiesService.getScriptProperties();

  let sent = 0;
  for (let i = 1; i < rows.length; i++) {
    const r = rows[i];
    if (!r[0] || r[10] === true || r[3] === 'Hoàn thành' || !r[7] || !r[5]) continue;

    const email = String(r[5]).trim().toLowerCase();
    const due = dateInput_(r[7]);
    if (!/^\S+@\S+\.\S+$/.test(email) || activeEmails.indexOf(email) < 0) continue;

    const days = Math.round((Date.parse(due + 'T00:00:00Z') - todayUtc) / 86400000);
    if (days < 0 || days > cfg.daysAhead) continue;

    const digest = Utilities.base64EncodeWebSafe(
      Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(r[0]) + '|' + due)
    ).replace(/=+$/, '').slice(0, 32);
    const key = 'REMINDER_SENT_' + digest;
    if (props.getProperty(key)) continue;
    if (MailApp.getRemainingDailyQuota() < 1) break;

    const link = ScriptApp.getService().getUrl() || '';
    const when = days === 0 ? 'hôm nay' : days + ' ngày nữa';
    const subject = 'Nhắc hạn task: ' + String(r[1]);
    const body =
      'Xin chào,\n\n' +
      'Task "' + String(r[1]) + '" sẽ đến hạn ' + when + ' (' + due + ').\n' +
      'Trạng thái: ' + String(r[3]) + '\n' +
      'Ưu tiên: ' + String(r[4]) + '\n' +
      (r[2] ? 'Mô tả: ' + String(r[2]) + '\n' : '') +
      (link ? 'Mở ứng dụng: ' + link + '\n' : '') +
      '\nĐây là email nhắc tự động từ TaskFlow.';

    MailApp.sendEmail(email, subject, body);
    props.setProperty(key, today);
    sent++;
  }

  return { sent: sent };
}
