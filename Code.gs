/**
 * บันทึกทัศนศึกษา — หลังบ้าน (Google Apps Script)
 * รูปภาพเก็บใน Google Drive / ข้อมูลเก็บใน Google Sheets ที่อยู่ในโฟลเดอร์เดียวกัน
 *
 * เริ่มใช้งาน: เลือกฟังก์ชัน setup แล้วกด "เรียกใช้" หนึ่งครั้ง
 * จากนั้น Deploy > New deployment > Web app
 *   Execute as: Me   |   Who has access: Anyone
 *
 * ไฟล์นี้ไม่มีรหัสลับอยู่ข้างใน (รหัสทั้งหมดเก็บใน Script Properties) จึงวางบน GitHub ได้
 */

const CONFIG = {
  ROOT_FOLDER_NAME: 'ทัศนศึกษา - ข้อมูลระบบ',
  // true  = รูปเปิดได้ด้วยลิงก์ตรงจาก Drive (เร็ว แต่ใครที่ได้ลิงก์รูปไปก็เปิดดูได้)
  // false = รูปเป็นส่วนตัวใน Drive ระบบส่งรูปให้เฉพาะคนที่เข้าสู่ระบบ (ช้ากว่า)
  LINK_SHARING: true,
  SESSION_DAYS: 30,
  MAX_PHOTOS_PER_POST: 10,
  MAX_PHOTO_BYTES: 3 * 1024 * 1024,
  MAX_PHOTOS_PER_DAY: 200
};

const TABLES = {
  Users: ['id', 'username', 'name', 'klass', 'role', 'status', 'salt', 'hash', 'tokenVer', 'avatar', 'bio', 'createdAt', 'studentId', 'mustChange'],
  Trips: ['id', 'title', 'place', 'startDate', 'endDate', 'teacher', 'levels', 'students', 'goal', 'status', 'createdBy', 'createdAt', 'stops'],
  Posts: ['id', 'tripId', 'userId', 'place', 'visitedAt', 'caption', 'learned', 'photos', 'createdAt', 'editedAt'],
  Comments: ['id', 'postId', 'userId', 'text', 'createdAt'],
  Likes: ['id', 'postId', 'userId', 'createdAt']
};

/* ───────────── ติดตั้งและดูแล (เรียกจากหน้า Apps Script เท่านั้น) ───────────── */

/** เรียกครั้งแรกครั้งเดียว (เรียกซ้ำได้ ข้อมูลเดิมไม่หาย) */
function setup() {
  const p = PropertiesService.getScriptProperties();
  if (!p.getProperty('SECRET')) p.setProperty('SECRET', Utilities.getUuid() + Utilities.getUuid());
  if (!p.getProperty('STUDENT_CODE')) p.setProperty('STUDENT_CODE', randomCode_(6));
  if (!p.getProperty('TEACHER_CODE')) p.setProperty('TEACHER_CODE', randomCode_(10));

  if (!p.getProperty('FOLDER_ID')) {
    p.setProperty('FOLDER_ID', DriveApp.createFolder(CONFIG.ROOT_FOLDER_NAME).getId());
  }
  if (!p.getProperty('SHEET_ID')) {
    const ss = SpreadsheetApp.create('ฐานข้อมูลทัศนศึกษา');
    DriveApp.getFileById(ss.getId()).moveTo(DriveApp.getFolderById(p.getProperty('FOLDER_ID')));
    p.setProperty('SHEET_ID', ss.getId());
  }
  const ss = SpreadsheetApp.openById(p.getProperty('SHEET_ID'));
  Object.keys(TABLES).forEach(function (name) {
    const sh = ss.getSheetByName(name) || ss.insertSheet(name);
    sh.getRange(1, 1, 1, TABLES[name].length).setValues([TABLES[name]]).setFontWeight('bold');
    sh.setFrozenRows(1);
  });
  SpreadsheetApp.flush();

  if (!read_('Users', true).some(function (u) { return u.role === 'admin'; })) {
    const pw = randomCode_(10);
    withLock_(function () {
      append_('Users', newUser_('admin', 'ผู้ดูแลระบบ', '', 'admin', pw));
    });
    Logger.log('บัญชีผู้ดูแล  ชื่อผู้ใช้: admin   รหัสผ่าน: ' + pw + '   (เปลี่ยนรหัสหลังเข้าใช้ครั้งแรก)');
  }
  Logger.log('รหัสเข้าร่วมสำหรับนักเรียน: ' + p.getProperty('STUDENT_CODE'));
  Logger.log('รหัสเข้าร่วมสำหรับครู: ' + p.getProperty('TEACHER_CODE'));
  Logger.log('โฟลเดอร์ใน Drive: https://drive.google.com/drive/folders/' + p.getProperty('FOLDER_ID'));
}

/** ลืมรหัสผ่านผู้ดูแล ให้เรียกฟังก์ชันนี้ แล้วดูรหัสใหม่ในบันทึกการดำเนินการ */
function resetAdminPassword() {
  const admin = read_('Users', true).filter(function (u) { return u.role === 'admin'; })[0];
  if (!admin) throw new Error('ไม่พบบัญชีผู้ดูแล ให้เรียก setup ก่อน');
  const pw = randomCode_(10);
  withLock_(function () { setPassword_(admin, pw, ''); });
  Logger.log('ชื่อผู้ใช้: ' + admin.username + '   รหัสผ่านใหม่: ' + pw);
}

/* ───────────── จุดรับคำขอ ───────────── */

function doGet() {
  return json_({ ok: true, data: 'ระบบบันทึกทัศนศึกษาทำงานอยู่' });
}

function doPost(e) {
  try {
    const req = JSON.parse(e.postData.contents);
    const open = { login: login_, register: register_ };
    if (Object.prototype.hasOwnProperty.call(open, req.action)) {
      return json_({ ok: true, data: open[req.action](req) });
    }
    if (!Object.prototype.hasOwnProperty.call(ROUTES, req.action)) fail_('ไม่รู้จักคำสั่งนี้');
    const me = auth_(req.token);
    if (me.mustChange === '1' && req.action !== 'start' && req.action !== 'changePassword') {
      fail_('ตั้งรหัสผ่านใหม่ก่อนเริ่มใช้งาน', 'MUST_CHANGE');
    }
    return json_({ ok: true, data: ROUTES[req.action](req, me) });
  } catch (err) {
    if (err.isUser) return json_({ ok: false, error: err.message, code: err.code || '' });
    console.error(err && err.stack || err);
    return json_({ ok: false, error: 'ระบบขัดข้อง ลองใหม่อีกครั้ง ถ้ายังไม่ได้ให้แจ้งผู้ดูแล', code: 'SERVER' });
  }
}

const ROUTES = {
  start: function (r, me) { return { me: selfUser_(me), trips: trips_() }; },
  feed: feed_, comments: comments_, profile: profile_, image: image_,
  saveTrip: saveTrip_, deleteTrip: deleteTrip_,
  uploadPhoto: uploadPhoto_, createPost: createPost_, editPost: editPost_, deletePost: deletePost_,
  like: like_, comment: comment_, deleteComment: deleteComment_,
  saveProfile: saveProfile_, changePassword: changePassword_,
  users: users_, setUser: setUser_, importUsers: importUsers_, setCodes: setCodes_
};

/* ───────────── บัญชีผู้ใช้ ───────────── */

function register_(r) {
  const username = username_(r.username);
  const name = text_(r.name, 60, 'ชื่อที่แสดง', true);
  const klass = text_(r.klass, 40, 'ชั้นหรือตำแหน่ง');
  checkPassword_(r.password);

  throttleCheck_('code', 40);
  const code = String(r.code || '').trim().toUpperCase();
  let role = '';
  if (code && code === prop_('TEACHER_CODE')) role = 'teacher';
  else if (code && code === prop_('STUDENT_CODE')) role = 'student';
  if (!role) { throttleHit_('code'); fail_('รหัสเข้าร่วมไม่ถูกต้อง ขอรหัสได้จากครูผู้ดูแลทริป'); }

  const user = newUser_(username, name, klass, role, r.password);
  withLock_(function () {
    usernameFree_(username, '');
    append_('Users', user);
  });
  return { token: makeToken_(user), me: selfUser_(user), trips: trips_() };
}

function login_(r) {
  const username = String(r.username || '').trim().toLowerCase().slice(0, 40);
  throttleCheck_('login:' + username, 8);
  const u = read_('Users').filter(function (x) { return x.username === username; })[0];
  if (!u || hashPassword_(String(r.password || ''), u.salt) !== u.hash) {
    throttleHit_('login:' + username);
    fail_('ชื่อผู้ใช้หรือรหัสผ่านไม่ถูกต้อง');
  }
  if (u.status !== 'active') fail_('บัญชีนี้ถูกระงับ ติดต่อผู้ดูแลระบบ');
  return { token: makeToken_(u), me: selfUser_(u), trips: trips_() };
}

function saveProfile_(r, me) {
  const patch = { username: username_(r.username, me), bio: text_(r.bio, 160, 'แนะนำตัว') };
  if (!me.studentId) { // ชื่อจริงและชั้นของบัญชีที่โรงเรียนสร้างให้ แก้เองไม่ได้
    patch.name = text_(r.name, 60, 'ชื่อที่แสดง', true);
    patch.klass = text_(r.klass, 40, 'ชั้นหรือตำแหน่ง');
  }
  if (r.avatar) patch.avatar = openRef_(r.avatar, me);
  withLock_(function () { usernameFree_(patch.username, me.id); update_('Users', me.id, patch); });
  if (patch.avatar && me.avatar) trash_([me.avatar]);
  return selfUser_(Object.assign({}, me, patch));
}

/** เปลี่ยนรหัสผ่าน; ครั้งแรกไม่ต้องถามรหัสเดิมซ้ำ และตั้งชื่อผู้ใช้ใหม่พร้อมกันได้ */
function changePassword_(r, me) {
  const first = me.mustChange === '1';
  if (!first) {
    throttleCheck_('login:' + me.username, 8);
    if (hashPassword_(String(r.current || ''), me.salt) !== me.hash) {
      throttleHit_('login:' + me.username);
      fail_('รหัสผ่านปัจจุบันไม่ถูกต้อง');
    }
  }
  checkPassword_(r.password);
  if (me.studentId && r.password.indexOf(me.studentId) >= 0) fail_('รหัสผ่านใหม่ต้องไม่มีรหัสประจำตัวนักเรียนอยู่ข้างใน');
  const username = first && r.username ? username_(r.username, me) : me.username;
  const u = withLock_(function () {
    usernameFree_(username, me.id);
    return setPassword_(Object.assign({}, me, { username: username }), r.password, '');
  });
  return { token: makeToken_(u), me: selfUser_(u) };
}

function username_(v, me) {
  const s = String(v || '').trim().toLowerCase();
  if (!/^[a-z0-9._]{3,20}$/.test(s)) fail_('ชื่อผู้ใช้ต้องเป็น a-z, 0-9, จุด หรือขีดล่าง ยาว 3-20 ตัว');
  if (s.indexOf('admin') >= 0 && !(me && me.role === 'admin')) fail_('ชื่อผู้ใช้นี้สงวนไว้ ลองชื่ออื่น');
  return s;
}

/** เรียกใต้ล็อกเท่านั้น */
function usernameFree_(username, myId) {
  if (read_('Users', true).some(function (u) { return u.username === username && u.id !== myId; })) {
    fail_('ชื่อผู้ใช้ "' + username + '" มีคนใช้แล้ว ลองชื่ออื่น');
  }
}

function profile_(r) {
  const u = read_('Users').filter(function (x) { return x.username === String(r.username); })[0];
  if (!u) fail_('ไม่พบผู้ใช้นี้');
  const posts = read_('Posts').filter(function (p) { return p.userId === u.id; }).reverse();
  return {
    user: publicUser_(u),
    posts: posts.map(function (p) {
      return { id: p.id, tripId: p.tripId, photo: photos_(p)[0] || '', count: photos_(p).length, caption: p.caption, place: p.place };
    })
  };
}

/* ───────────── ผู้ดูแลระบบ ───────────── */

function users_(r, me) {
  need_(me.role === 'admin');
  return {
    users: read_('Users').map(function (u) {
      return Object.assign(publicUser_(u), { id: u.id, status: u.status, studentId: u.studentId, mustChange: u.mustChange === '1' });
    }),
    codes: { student: prop_('STUDENT_CODE'), teacher: prop_('TEACHER_CODE') }
  };
}

function setUser_(r, me) {
  need_(me.role === 'admin');
  if (r.id === me.id) fail_('เปลี่ยนสิทธิ์ของบัญชีตัวเองไม่ได้');
  return withLock_(function () {
    const u = byId_('Users', r.id);
    if (r.resetPassword) {
      const pw = randomCode_(8);
      setPassword_(u, pw, '1');
      return { password: pw };
    }
    const patch = {};
    if (['student', 'teacher', 'admin'].indexOf(r.role) >= 0) patch.role = r.role;
    if (['active', 'suspended'].indexOf(r.status) >= 0) patch.status = r.status;
    update_('Users', u.id, patch);
    return {};
  });
}

/**
 * สร้างบัญชีนักเรียนจากรายชื่อ ครั้งละไม่เกิน 20 คน (หน้าเว็บแบ่งส่งให้)
 * รหัสผ่านแรก = รหัสประจำตัวนักเรียน และต้องเปลี่ยนเมื่อเข้าครั้งแรก
 */
function importUsers_(r, me) {
  need_(me.role === 'admin');
  const rows = Array.isArray(r.rows) ? r.rows.slice(0, 20) : [];
  const have = {}, errors = [], users = [];
  let skipped = 0;
  read_('Users', true).forEach(function (u) { if (u.studentId) have[u.studentId] = true; });
  rows.forEach(function (x) {
    try {
      const sid = String(x.studentId || '').trim();
      if (!/^\d{5}$/.test(sid)) fail_('รหัสประจำตัวต้องเป็นตัวเลข 5 หลัก');
      if (have[sid]) { skipped++; return; }
      const u = newUser_(username_(x.username), text_(x.name, 60, 'ชื่อจริง', true), text_(x.klass, 40, 'ชั้น'), 'student', sid);
      u.studentId = sid;
      u.mustChange = '1';
      have[sid] = true;
      users.push(u);
    } catch (e) { if (!e.isUser) throw e; errors.push(String(x.name || '') + ': ' + e.message); }
  });
  const added = withLock_(function () {
    const names = {}, sids = {};
    read_('Users', true).forEach(function (u) { names[u.username] = true; if (u.studentId) sids[u.studentId] = true; });
    const ok = users.filter(function (u) {
      if (sids[u.studentId]) { skipped++; return false; }
      if (names[u.username]) { errors.push(u.name + ': ชื่อผู้ใช้ "' + u.username + '" มีคนใช้แล้ว'); return false; }
      return (names[u.username] = sids[u.studentId] = true);
    });
    if (ok.length) appendAll_('Users', ok);
    return ok.length;
  });
  return { added: added, skipped: skipped, errors: errors };
}

/** สุ่มรหัสเข้าร่วมชุดใหม่ (ใช้เมื่อรหัสเดิมหลุดออกไป) */
function setCodes_(r, me) {
  need_(me.role === 'admin');
  const p = PropertiesService.getScriptProperties();
  p.setProperty('STUDENT_CODE', randomCode_(6));
  p.setProperty('TEACHER_CODE', randomCode_(10));
  PROPS_ = null;
  return { student: prop_('STUDENT_CODE'), teacher: prop_('TEACHER_CODE') };
}

/* ───────────── ทริป ───────────── */

function trips_() {
  const info = {};
  read_('Posts').forEach(function (p) {
    const t = info[p.tripId] = info[p.tripId] || { posts: 0, photos: 0, cover: '' };
    const ph = photos_(p);
    t.posts++;
    t.photos += ph.length;
    if (!t.cover && ph.length) t.cover = ph[0];
  });
  return read_('Trips').map(function (t) {
    return Object.assign({}, t, info[t.id] || { posts: 0, photos: 0, cover: '' });
  }).sort(function (a, b) { return a.startDate < b.startDate ? 1 : -1; });
}

function saveTrip_(r, me) {
  need_(isStaff_(me));
  const d = {
    title: text_(r.title, 120, 'ชื่อทริป', true),
    place: text_(r.place, 120, 'จุดหมาย', true),
    startDate: date_(r.startDate),
    endDate: date_(r.endDate || r.startDate),
    teacher: text_(r.teacher, 200, 'ครูผู้ควบคุม'),
    levels: text_(r.levels, 80, 'ระดับชั้น'),
    students: String(Math.max(0, Math.min(9999, parseInt(r.students, 10) || 0))),
    goal: text_(r.goal, 1000, 'วัตถุประสงค์'),
    stops: stops_(r.stops),
    status: r.status === 'closed' ? 'closed' : 'open'
  };
  if (d.endDate < d.startDate) fail_('วันกลับต้องไม่มาก่อนวันไป');
  const id = withLock_(function () {
    if (r.id) { byId_('Trips', r.id); update_('Trips', r.id, d); return r.id; }
    const row = Object.assign({ id: newId_(), createdBy: me.id, createdAt: now_() }, d);
    append_('Trips', row);
    return row.id;
  });
  return { id: id, trips: trips_() };
}

/** จุดแวะตามแผน บรรทัดละ 1 จุด */
function stops_(v) {
  const list = String(v || '').split(/\r?\n/).map(function (s) { return s.trim(); })
    .filter(function (s, i, a) { return s && a.indexOf(s) === i; });
  if (list.length > 30) fail_('กำหนดจุดแวะได้ไม่เกิน 30 จุด');
  return list.map(function (s) { return text_(s, 80, 'ชื่อจุดแวะ'); }).join('\n');
}

function deleteTrip_(r, me) {
  need_(isStaff_(me));
  withLock_(function () {
    byId_('Trips', r.id);
    if (read_('Posts', true).some(function (p) { return p.tripId === r.id; })) {
      fail_('ทริปนี้มีโพสต์อยู่แล้วจึงลบไม่ได้ ให้ปิดรับโพสต์แทน');
    }
    remove_('Trips', function (t) { return t.id === r.id; });
  });
  return { trips: trips_() };
}

/* ───────────── โพสต์และรูป ───────────── */

function feed_(r, me) {
  let posts = read_('Posts').filter(function (p) { return p.tripId === r.tripId; });

  const stops = {};
  posts.forEach(function (p) {
    const s = stops[p.place] = stops[p.place] || { place: p.place, first: p.visitedAt, posts: 0, photo: '' };
    s.posts++;
    if (p.visitedAt < s.first) s.first = p.visitedAt;
    if (!s.photo) s.photo = photos_(p)[0] || '';
  });

  if (r.place) posts = posts.filter(function (p) { return p.place === r.place; });
  posts = posts.slice().reverse();
  let from = 0;
  if (r.after) from = posts.map(function (p) { return p.id; }).indexOf(r.after) + 1;
  const limit = Math.min(500, Math.max(1, Number(r.limit) || 10));
  const page = posts.slice(from, from + limit);
  return {
    stops: Object.keys(stops).map(function (k) { return stops[k]; })
      .sort(function (a, b) { return a.first < b.first ? -1 : 1; }),
    posts: viewPosts_(page, me),
    more: posts.length > from + limit
  };
}

function viewPosts_(posts, me) {
  const want = {}, users = userMap_(), likes = {}, liked = {}, comments = {};
  posts.forEach(function (p) { want[p.id] = true; });
  read_('Likes').forEach(function (l) {
    if (!want[l.postId]) return;
    likes[l.postId] = (likes[l.postId] || 0) + 1;
    if (l.userId === me.id) liked[l.postId] = true;
  });
  read_('Comments').forEach(function (c) {
    if (want[c.postId]) (comments[c.postId] = comments[c.postId] || []).push(c);
  });
  return posts.map(function (p) {
    const cs = comments[p.id] || [];
    return {
      id: p.id, tripId: p.tripId, author: users[p.userId] || GHOST_, place: p.place, visitedAt: p.visitedAt,
      caption: p.caption, learned: p.learned, photos: photos_(p), createdAt: p.createdAt, edited: !!p.editedAt,
      likes: likes[p.id] || 0, liked: !!liked[p.id],
      commentCount: cs.length, comments: cs.slice(-2).map(function (c) { return viewComment_(c, users, me); }),
      canEdit: p.userId === me.id, canDelete: p.userId === me.id || isStaff_(me)
    };
  });
}

/** รับรูปทีละใบ คืน "ใบรับรูป" ที่ลงลายเซ็นไว้ ใช้แนบกับโพสต์ได้เฉพาะคนที่อัป */
function uploadPhoto_(r, me) {
  throttleCheck_('photo:' + me.id, CONFIG.MAX_PHOTOS_PER_DAY, 21600);
  let folderName = 'รูปโปรไฟล์';
  if (!r.avatar) {
    const t = byId_('Trips', r.tripId);
    if (t.status !== 'open') fail_('ทริปนี้ปิดรับโพสต์แล้ว');
    folderName = t.startDate + ' ' + t.title;
  }
  const raw = String(r.data || '');
  if (raw.length > CONFIG.MAX_PHOTO_BYTES * 1.4) fail_('รูปใหญ่เกินไป');
  const bytes = Utilities.base64Decode(raw);
  if ((bytes[0] & 255) !== 0xFF || (bytes[1] & 255) !== 0xD8) fail_('ไฟล์นี้ไม่ใช่รูปภาพที่รองรับ');

  const stamp = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyyMMdd-HHmmss');
  const name = stamp + '_' + me.username + '_' + randomCode_(4) + '.jpg';
  const file = photoFolder_(r.avatar ? 'avatar' : r.tripId, folderName)
    .createFile(Utilities.newBlob(bytes, 'image/jpeg', name));
  if (CONFIG.LINK_SHARING) {
    // บางโดเมนโรงเรียนห้ามแชร์ออกนอกองค์กร ถ้าแชร์ไม่ได้ หน้าเว็บจะขอรูปผ่านคำสั่ง image แทน
    try { file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) { console.warn(e); }
  }
  throttleHit_('photo:' + me.id, 21600);
  return { ref: file.getId() + '.' + sign_('photo|' + file.getId() + '|' + me.id) };
}

function photoFolder_(key, name) {
  const p = PropertiesService.getScriptProperties();
  const prop = 'FOLDER_' + key;
  const id = p.getProperty(prop);
  if (id) return DriveApp.getFolderById(id);
  return withLock_(function () {
    const again = p.getProperty(prop);
    if (again) return DriveApp.getFolderById(again);
    const f = DriveApp.getFolderById(prop_('FOLDER_ID')).createFolder(name);
    p.setProperty(prop, f.getId());
    return f;
  });
}

function createPost_(r, me) {
  const refs = Array.isArray(r.photos) ? r.photos : [];
  if (!refs.length) fail_('เลือกรูปอย่างน้อย 1 รูป');
  if (refs.length > CONFIG.MAX_PHOTOS_PER_POST) fail_('แนบได้ไม่เกิน ' + CONFIG.MAX_PHOTOS_PER_POST + ' รูปต่อโพสต์');
  const post = Object.assign({
    id: cid_(r.cid), tripId: r.tripId, userId: me.id,
    photos: refs.map(function (x) { return openRef_(x, me); }).join(','),
    createdAt: now_(), editedAt: ''
  }, postFields_(r));
  const trip = read_('Trips').filter(function (t) { return t.id === r.tripId; })[0] || byId_('Trips', r.tripId);
  if (trip.status !== 'open') fail_('ทริปนี้ปิดรับโพสต์แล้ว');
  add_('Posts', post);
  return viewPosts_([post], me)[0];
}

/** หน้าเว็บส่งรหัสประจำรายการมา ถ้าส่งซ้ำเพราะเน็ตหลุดจะไม่เกิดรายการซ้อน */
function cid_(v) { return /^[a-f0-9]{20}$/.test(String(v || '')) ? String(v) : newId_(); }

function editPost_(r, me) {
  const d = postFields_(r);
  const post = withLock_(function () {
    const p = byId_('Posts', r.id);
    need_(p.userId === me.id);
    d.editedAt = now_();
    update_('Posts', p.id, d);
    return Object.assign({}, p, d);
  });
  return viewPosts_([post], me)[0];
}

function postFields_(r) {
  const v = String(r.visitedAt || '');
  if (!/^\d{4}-\d\d-\d\dT\d\d:\d\d$/.test(v)) fail_('ระบุวันและเวลาที่ไปถึง');
  return {
    place: text_(r.place, 80, 'สถานที่', true), visitedAt: v,
    caption: text_(r.caption, 2000, 'บันทึก'), learned: text_(r.learned, 1000, 'สิ่งที่ได้เรียนรู้')
  };
}

function deletePost_(r, me) {
  const p = withLock_(function () {
    const x = byId_('Posts', r.id);
    need_(x.userId === me.id || isStaff_(me));
    remove_('Posts', function (y) { return y.id === x.id; });
    remove_('Comments', function (y) { return y.postId === x.id; });
    remove_('Likes', function (y) { return y.postId === x.id; });
    return x;
  });
  trash_(photos_(p)); // ไปอยู่ในถังขยะของ Drive กู้คืนได้ 30 วัน
  return {};
}

/** ส่งรูปผ่านระบบ ใช้เมื่อเปิดลิงก์ตรงจาก Drive ไม่ได้ */
function image_(r) {
  const id = String(r.id || '');
  const known = read_('Posts').some(function (p) { return photos_(p).indexOf(id) >= 0; }) ||
    read_('Users').some(function (u) { return id && u.avatar === id; });
  if (!known) fail_('ไม่พบรูปนี้');
  const b = DriveApp.getFileById(id).getBlob();
  return 'data:image/jpeg;base64,' + Utilities.base64Encode(b.getBytes());
}

/* ───────────── ถูกใจและความคิดเห็น ───────────── */

function like_(r, me) {
  postExists_(r.postId);
  const id = r.postId + ':' + me.id;
  const rows = read_('Likes').filter(function (l) { return l.postId === r.postId; });
  const others = rows.filter(function (l) { return l.id !== id; }).length;
  if (r.on) {
    if (others === rows.length) add_('Likes', { id: id, postId: r.postId, userId: me.id, createdAt: now_() });
  } else {
    withLock_(function () { remove_('Likes', function (l) { return l.id === id; }); });
  }
  return { likes: others + (r.on ? 1 : 0), liked: !!r.on };
}

/** ตรวจจากแคชก่อน (เร็วกว่าเปิดชีตมาก) ไม่เจอจึงอ่านชีตจริง */
function postExists_(id) {
  if (!read_('Posts').some(function (p) { return p.id === id; })) byId_('Posts', id);
}

function comments_(r, me) {
  const users = userMap_();
  return read_('Comments').filter(function (c) { return c.postId === r.postId; })
    .map(function (c) { return viewComment_(c, users, me); });
}

function comment_(r, me) {
  const c = { id: cid_(r.cid), postId: r.postId, userId: me.id, text: text_(r.text, 500, 'ความคิดเห็น', true), createdAt: now_() };
  throttleCheck_('comment:' + me.id, 60);
  postExists_(r.postId);
  add_('Comments', c);
  throttleHit_('comment:' + me.id);
  return viewComment_(c, userMap_(), me);
}

function deleteComment_(r, me) {
  withLock_(function () {
    const c = byId_('Comments', r.id);
    need_(c.userId === me.id || isStaff_(me));
    remove_('Comments', function (x) { return x.id === c.id; });
  });
  return {};
}

function viewComment_(c, users, me) {
  return {
    id: c.id, author: users[c.userId] || GHOST_, text: c.text, createdAt: c.createdAt,
    canDelete: c.userId === me.id || isStaff_(me)
  };
}

/* ───────────── ตัวช่วย: ตาราง (อ่านผ่านแคช เขียนใต้ล็อก) ───────────── */

let SS_ = null, PROPS_ = null, MEMO_ = {};

function prop_(k) {
  if (!PROPS_) PROPS_ = PropertiesService.getScriptProperties().getProperties();
  if (!PROPS_[k]) throw new Error('ยังไม่ได้เรียก setup (' + k + ')');
  return PROPS_[k];
}

function sheet_(name) {
  if (!SS_) SS_ = SpreadsheetApp.openById(prop_('SHEET_ID'));
  return SS_.getSheetByName(name);
}

/**
 * fresh = true อ่านจากชีตโดยตรง ได้ทุกแถวตามจริง (ใช้ก่อนแก้หรือลบ)
 * แบบปกติอ่านผ่านแคช และนับรายการ id ซ้ำเป็นรายการเดียว (เกิดได้เมื่อหน้าเว็บส่งซ้ำเพราะเน็ตหลุด)
 */
function read_(name, fresh) {
  if (!fresh && MEMO_[name]) return MEMO_[name];
  const cache = CacheService.getScriptCache();
  let ver = '';
  if (!fresh) {
    ver = cache.get('v:' + name);
    if (!ver) { ver = randomCode_(8); cache.put('v:' + name, ver, 21600); }
    const key = 't:' + name + ':' + ver + ':';
    const n = Number(cache.get(key + 'n') || 0);
    if (n) {
      const keys = [];
      for (let i = 0; i < n; i++) keys.push(key + i);
      const got = cache.getAll(keys);
      if (Object.keys(got).length === n) {
        return (MEMO_[name] = JSON.parse(keys.map(function (k) { return got[k]; }).join('')));
      }
    }
  }
  const cols = TABLES[name];
  const sh = sheet_(name);
  const last = sh.getLastRow();
  const values = last > 1 ? sh.getRange(2, 1, last - 1, cols.length).getValues() : [];
  const seen = {};
  const rows = values.map(function (v, i) {
    const o = {};
    cols.forEach(function (c, j) { o[c] = String(v[j]).replace(/^\u200B/, ''); });
    if (fresh) o._row = i + 2;
    return o;
  }).filter(function (o) {
    if (!o.id || (!fresh && seen[o.id])) return false;
    return (seen[o.id] = true);
  });

  if (!fresh) {
    MEMO_[name] = rows;
    const s = JSON.stringify(rows), key = 't:' + name + ':' + ver + ':', put = {};
    let n = 0;
    for (let i = 0; i < s.length; i += 30000) put[key + n++] = s.slice(i, i + 30000);
    if (n <= 60) {
      put[key + 'n'] = String(n);
      try { cache.putAll(put, 21600); } catch (e) { console.warn(e); }
    }
  }
  return rows;
}

/** \u200B นำหน้ากันข้อความที่ขึ้นต้นด้วย = + ' ไม่ให้ชีตตีความเป็นสูตร */
function cell_(v) {
  const s = v === undefined || v === null ? '' : String(v);
  return /^[=+'\u200B]/.test(s) ? '\u200B' + s : s;
}

function touch_(name) {
  SpreadsheetApp.flush();
  delete MEMO_[name];
  CacheService.getScriptCache().put('v:' + name, randomCode_(8), 21600);
}

/**
 * เพิ่มแถวท้ายชีตโดยไม่ต้องต่อคิวล็อก (appendRow ของ Google รับหลายคนพร้อมกันได้ แถวไม่ทับกัน)
 * ใช้กับโพสต์ คอมเมนต์ และไลค์ ซึ่งมีคนทำพร้อมกันมาก; \u200B กันชีตแปลงข้อความเป็นวันที่ ตัวเลข หรือสูตร
 */
function add_(name, obj) {
  sheet_(name).appendRow(TABLES[name].map(function (c) {
    const s = obj[c] === undefined || obj[c] === null ? '' : String(obj[c]);
    return s && '\u200B' + s;
  }));
  touch_(name);
}

function append_(name, obj) { appendAll_(name, [obj]); }

function appendAll_(name, list) {
  const sh = sheet_(name), cols = TABLES[name], row = sh.getLastRow() + 1;
  const short = row + list.length - 1 - sh.getMaxRows();
  if (short > 0) sh.insertRowsAfter(sh.getMaxRows(), short + 200);
  sh.getRange(row, 1, list.length, cols.length).setNumberFormat('@')
    .setValues(list.map(function (obj) { return cols.map(function (c) { return cell_(obj[c]); }); }));
  touch_(name);
}

function update_(name, id, patch) {
  const row = byId_(name, id), cols = TABLES[name];
  const next = Object.assign({}, row, patch);
  sheet_(name).getRange(row._row, 1, 1, cols.length).setNumberFormat('@')
    .setValues([cols.map(function (c) { return cell_(next[c]); })]);
  touch_(name);
}

function remove_(name, test) {
  const rows = read_(name, true).filter(test), sh = sheet_(name);
  if (!rows.length) return;
  // กันแถวสุดท้ายที่ไม่ได้ถูกตรึงโดนลบ (ชีตห้ามลบแถวจนหมด)
  if (sh.getMaxRows() - rows.length < 2) sh.insertRowsAfter(sh.getMaxRows(), 10);
  rows.reverse().forEach(function (r) { sh.deleteRow(r._row); });
  touch_(name);
}

function byId_(name, id) {
  const x = read_(name, true).filter(function (r) { return r.id === String(id); })[0];
  if (!x) fail_('ไม่พบรายการนี้ อาจถูกลบไปแล้ว', 'GONE');
  return x;
}

function withLock_(fn) {
  const lock = LockService.getScriptLock();
  // รอไม่นาน เพราะคำขอที่รออยู่ก็กินโควตา 30 งานพร้อมกันของ Google; หน้าเว็บจะลองใหม่เอง
  if (!lock.tryLock(8000)) fail_('มีคนใช้งานพร้อมกันมาก ลองใหม่อีกครั้ง', 'BUSY');
  try { return fn(); } finally { lock.releaseLock(); }
}

/* ───────────── ตัวช่วย: ความปลอดภัย ───────────── */

function hmac_(s, key) {
  return Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(s, key, Utilities.Charset.UTF_8));
}
function sign_(s) { return hmac_(s, prop_('SECRET')); }

function hashPassword_(pw, salt) {
  const key = prop_('SECRET');
  let h = salt + '|' + pw;
  for (let i = 0; i < 300; i++) h = hmac_(salt + h, key);
  return h;
}

function checkPassword_(pw) {
  if (typeof pw !== 'string' || pw.length < 8) fail_('รหัสผ่านต้องยาวอย่างน้อย 8 ตัว');
  if (pw.length > 100) fail_('รหัสผ่านยาวเกินไป');
}

function newUser_(username, name, klass, role, pw) {
  const salt = Utilities.getUuid();
  return {
    id: newId_(), username: username, name: name, klass: klass, role: role, status: 'active',
    salt: salt, hash: hashPassword_(pw, salt), tokenVer: randomCode_(6), avatar: '', bio: '', createdAt: now_()
  };
}

/** เปลี่ยนรหัสแล้ว tokenVer เปลี่ยนตาม ทุกเครื่องที่เข้าสู่ระบบค้างไว้จะหลุด */
function setPassword_(u, pw, mustChange) {
  const salt = Utilities.getUuid();
  const patch = { username: u.username, salt: salt, hash: hashPassword_(pw, salt), tokenVer: randomCode_(6), mustChange: mustChange };
  update_('Users', u.id, patch);
  return Object.assign({}, u, patch);
}

function makeToken_(u) {
  const body = u.id + '.' + u.tokenVer + '.' + (Date.now() + CONFIG.SESSION_DAYS * 864e5);
  return body + '.' + sign_('token|' + body);
}

function auth_(token) {
  const p = String(token || '').split('.');
  const body = p.slice(0, 3).join('.');
  if (p.length === 4 && sign_('token|' + body) === p[3] && Number(p[2]) > Date.now()) {
    const u = read_('Users').filter(function (x) { return x.id === p[0]; })[0];
    if (u && u.status === 'active' && u.tokenVer === p[1]) return u;
  }
  fail_('กรุณาเข้าสู่ระบบอีกครั้ง', 'AUTH');
}

function openRef_(ref, me) {
  const i = String(ref).indexOf('.');
  const id = String(ref).slice(0, i);
  if (i < 1 || sign_('photo|' + id + '|' + me.id) !== String(ref).slice(i + 1)) fail_('รูปไม่ถูกต้อง เลือกรูปใหม่อีกครั้ง');
  return id;
}

function throttleCheck_(key, max) {
  if (Number(CacheService.getScriptCache().get('th:' + key) || 0) >= max) {
    fail_('ทำรายการถี่เกินไป รอสักครู่แล้วลองใหม่');
  }
}
function throttleHit_(key, secs) {
  const c = CacheService.getScriptCache();
  c.put('th:' + key, String(Number(c.get('th:' + key) || 0) + 1), secs || 600);
}

/* ───────────── ตัวช่วย: ทั่วไป ───────────── */

const GHOST_ = { username: '', name: 'ผู้ใช้ที่ถูกลบ', klass: '', role: 'student', avatar: '', bio: '' };

function publicUser_(u) {
  return { username: u.username, name: u.name, klass: u.klass, role: u.role, avatar: u.avatar, bio: u.bio };
}
/** ข้อมูลบัญชีที่ส่งให้เจ้าของบัญชีเท่านั้น */
function selfUser_(u) {
  return Object.assign(publicUser_(u), { mustChange: u.mustChange === '1', fixedName: !!u.studentId });
}
function userMap_() {
  const m = {};
  read_('Users').forEach(function (u) { m[u.id] = publicUser_(u); });
  return m;
}
function photos_(p) { return p.photos ? p.photos.split(',') : []; }
function isStaff_(u) { return u.role === 'teacher' || u.role === 'admin'; }
function need_(ok) { if (!ok) fail_('บัญชีนี้ไม่มีสิทธิ์ทำรายการนี้'); }
function now_() { return new Date().toISOString(); }
function newId_() { return Utilities.getUuid().replace(/-/g, '').slice(0, 20); }

function text_(v, max, label, required) {
  const s = String(v === undefined || v === null ? '' : v).trim();
  if (required && !s) fail_('กรอก' + label);
  if (s.length > max) fail_(label + 'ยาวเกิน ' + max + ' ตัวอักษร');
  return s;
}
function date_(v) {
  if (!/^\d{4}-\d\d-\d\d$/.test(String(v || ''))) fail_('ระบุวันที่เดินทาง');
  return String(v);
}
/** ตัดตัวที่อ่านสับสน (0 O 1 I L) ออก; ใช้ UUID v4 เป็นแหล่งสุ่ม */
function randomCode_(n) {
  const abc = 'ABCDEFGHJKMNPQRSTUVWXYZ23456789';
  const b = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, Utilities.getUuid() + Utilities.getUuid());
  let s = '';
  for (let i = 0; i < n; i++) s += abc[(b[i] & 255) % abc.length];
  return s;
}
function trash_(ids) {
  ids.forEach(function (id) {
    try { DriveApp.getFileById(id).setTrashed(true); } catch (e) { console.warn(e); }
  });
}
function fail_(msg, code) {
  const e = new Error(msg);
  e.isUser = true;
  e.code = code;
  throw e;
}
function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
