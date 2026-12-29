/**
 * 틀린그림찾기 서버 (구글 Apps Script)
 * - 게임 목록·정답 위치는 이 시트의 'games' 탭에 저장
 * - 사진은 내 드라이브 폴더에 저장하고, 시트에는 그 주소만 적음
 * - 관리자 비밀번호는 코드가 아니라 '스크립트 속성'(ADMIN_PW)에 보관
 */

const SHEET_NAME = 'games';
const HEADERS = ['id', 'code', 'name', 'w', 'h', 'timeLimitSec', 'regions', 'originalUrl', 'modifiedUrl', 'createdAt', 'approved', 'likes'];
const COL = {}; HEADERS.forEach(function (h, i) { COL[h] = i; });

/* ---------- 처음 한 번만 실행하는 준비 함수 ---------- */
function setup() {
  sheet_();
  const p = PropertiesService.getScriptProperties();
  if (!p.getProperty('FOLDER_ID')) {
    const folder = DriveApp.createFolder('틀린그림찾기 사진');
    p.setProperty('FOLDER_ID', folder.getId());
  }
  Logger.log('준비 완료. 이제 스크립트 속성에 ADMIN_PW(관리자 비밀번호)를 등록하세요.');
}

/* ---------- 웹 앱 진입점 ---------- */
function doGet() {
  return out_({ ok: true, message: '틀린그림찾기 서버가 켜져 있어요.' });
}

function doPost(e) {
  try {
    const req = JSON.parse(e.postData.contents);
    const fn = ACTIONS[req.action];
    if (!fn) throw new Error('unknown-action');
    return out_(Object.assign({ ok: true }, fn(req)));
  } catch (err) {
    return out_({ ok: false, error: String((err && err.message) || err) });
  }
}

const ACTIONS = {
  list: list_,
  get: get_,
  save: save_,
  update: update_,
  delete: delete_,
  adminLogin: adminLogin_,
  approve: approve_,
  like: like_,
};

function out_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

/* ---------- 도구 ---------- */
function props_() { return PropertiesService.getScriptProperties(); }

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]);
    sh.setFrozenRows(1);
  }
  // 예전에 만든 시트에는 'likes' 칸이 없으니 머리글을 채워 둠
  if (sh.getRange(1, COL.likes + 1).getValue() !== 'likes') sh.getRange(1, COL.likes + 1).setValue('likes');
  // id, code 칸이 숫자나 날짜로 바뀌지 않도록 '텍스트' 형식으로 고정
  sh.getRange(1, 1, sh.getMaxRows(), 2).setNumberFormat('@');
  return sh;
}

function isAdmin_(pw) {
  const real = props_().getProperty('ADMIN_PW');
  return !!(real && pw && String(pw) === String(real));
}

function findRow_(sh, id) {
  const values = sh.getDataRange().getValues();
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][COL.id]) === String(id)) return { index: i + 1, row: values[i] };
  }
  return null;
}

function isApproved_(row) {
  const v = row[COL.approved];
  return !(v === false || String(v).toUpperCase() === 'FALSE');   // 표시가 없는 예전 줄은 공개로 본다
}

function codeMatches_(row, code) {
  const c = String(code || '').trim().toUpperCase();
  return !!c && c === String(row[COL.code]).toUpperCase();
}

function canEdit_(row, req) {
  if (isAdmin_(req.adminPw)) return true;
  return codeMatches_(row, req.code);
}

function parseDataUrl_(s) {
  const m = /^data:(image\/[a-zA-Z+.-]+);base64,(.+)$/.exec(String(s || ''));
  if (!m) throw new Error('bad-image');
  return { mime: m[1], b64: m[2] };
}

function fileIdFromUrl_(url) {
  const m = /\/d\/([^\/?#]+)/.exec(String(url));
  if (!m) throw new Error('bad-file-url');
  return m[1];
}

function fileToDataUrl_(url) {
  const blob = DriveApp.getFileById(fileIdFromUrl_(url)).getBlob();
  return 'data:' + blob.getContentType() + ';base64,' + Utilities.base64Encode(blob.getBytes());
}

function cleanRegions_(regions, w, h) {
  if (!Array.isArray(regions) || regions.length < 1 || regions.length > 30) throw new Error('bad-regions');
  return regions.map(function (r) {
    const x = Math.max(0, Math.round(Number(r.x))), y = Math.max(0, Math.round(Number(r.y)));
    const rw = Math.min(w - x, Math.round(Number(r.w))), rh = Math.min(h - y, Math.round(Number(r.h)));
    if (!(rw >= 5 && rh >= 5)) throw new Error('bad-regions');
    return { x: x, y: y, w: rw, h: rh };
  });
}

function newCode_() {
  // 헷갈리는 0/O/1/I 제외, 첫 글자는 항상 영문
  const letters = 'ABCDEFGHJKLMNPQRSTUVWXY';
  const chars = letters + '23456789';
  let s = letters.charAt(Math.floor(Math.random() * letters.length));
  for (let i = 0; i < 5; i++) s += chars.charAt(Math.floor(Math.random() * chars.length));
  return s;
}

function withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return fn(); } finally { lock.releaseLock(); }
}

/* ---------- 동작들 ---------- */
// 목록: 코드·사진·정답 위치는 보내지 않고 제목만 보냄
// 승인된 게임만 보여 주고, 관리자에게는 전부, 만든 사람에게는 자기 게임(req.mine = {게임번호: 수정코드})도 보여 줌
function list_(req) {
  const admin = isAdmin_(req.adminPw);
  const mine = req.mine || {};
  const values = sheet_().getDataRange().getValues();
  const games = [];
  for (let i = 1; i < values.length; i++) {
    const r = values[i];
    if (!r[COL.id]) continue;
    const ok = isApproved_(r);
    if (!ok && !admin && !codeMatches_(r, mine[String(r[COL.id])])) continue;
    games.push({ id: String(r[COL.id]), name: String(r[COL.name] || ''), approved: ok, createdAt: Number(r[COL.createdAt]) || 0, likes: Number(r[COL.likes]) || 0 });
  }
  games.sort(function (a, b) { return b.createdAt - a.createdAt; });
  return { games: games };
}

function get_(req) {
  const found = findRow_(sheet_(), req.id);
  if (!found) throw new Error('not-found');
  const r = found.row;
  if (!isApproved_(r) && !canEdit_(r, req)) throw new Error('not-found');   // 승인 전 게임은 만든 사람과 관리자만
  const game = {
    id: String(r[COL.id]),
    name: String(r[COL.name] || ''),
    w: Number(r[COL.w]), h: Number(r[COL.h]),
    timeLimitSec: Number(r[COL.timeLimitSec]),
    likes: Number(r[COL.likes]) || 0,
    regions: JSON.parse(r[COL.regions]),
    originalUrl: fileToDataUrl_(r[COL.originalUrl]),
    modifiedUrl: fileToDataUrl_(r[COL.modifiedUrl]),
  };
  return { game: game, canEdit: canEdit_(r, req) };
}

function save_(req) {
  const name = String(req.name || '').trim().slice(0, 40);
  if (!name) throw new Error('bad-name');
  const w = Math.round(Number(req.w)), h = Math.round(Number(req.h));
  if (!(w > 0 && w <= 2000 && h > 0 && h <= 4000)) throw new Error('bad-size');
  const timeLimitSec = Math.max(10, Math.min(3600, Math.round(Number(req.timeLimitSec))));
  const regions = cleanRegions_(req.regions, w, h);
  const orig = parseDataUrl_(req.original), mod = parseDataUrl_(req.modified);
  if (orig.b64.length > 4000000 || mod.b64.length > 4000000) throw new Error('image-too-large');

  const approved = isAdmin_(req.adminPw);   // 관리자가 만들면 바로 공개, 학생이 만들면 승인 대기
  const id = Utilities.getUuid().replace(/-/g, '').slice(0, 10);
  const code = newCode_();
  const folder = DriveApp.getFolderById(props_().getProperty('FOLDER_ID'));
  const ext = function (mime) { return mime.indexOf('png') >= 0 ? '.png' : '.jpg'; };
  const f1 = folder.createFile(Utilities.newBlob(Utilities.base64Decode(orig.b64), orig.mime, id + '_original' + ext(orig.mime)));
  const f2 = folder.createFile(Utilities.newBlob(Utilities.base64Decode(mod.b64), mod.mime, id + '_modified' + ext(mod.mime)));

  withLock_(function () {
    sheet_().appendRow([id, code, name, w, h, timeLimitSec, JSON.stringify(regions), f1.getUrl(), f2.getUrl(), Date.now(), approved, 0]);
  });
  return { id: id, code: code, approved: approved };
}

function update_(req) {
  const sh = sheet_();
  return withLock_(function () {
    const found = findRow_(sh, req.id);
    if (!found) throw new Error('not-found');
    if (!canEdit_(found.row, req)) throw new Error('wrong-code');
    const name = String(req.name || '').trim().slice(0, 40);
    if (!name) throw new Error('bad-name');
    const regions = cleanRegions_(req.regions, Number(found.row[COL.w]), Number(found.row[COL.h]));
    sh.getRange(found.index, COL.name + 1).setValue(name);
    sh.getRange(found.index, COL.regions + 1).setValue(JSON.stringify(regions));
    if (req.timeLimitSec !== undefined) {
      sh.getRange(found.index, COL.timeLimitSec + 1).setValue(Math.max(10, Math.min(3600, Math.round(Number(req.timeLimitSec)))));
    }
    return {};
  });
}

function delete_(req) {
  if (!isAdmin_(req.adminPw)) throw new Error('admin-only');
  const sh = sheet_();
  return withLock_(function () {
    const found = findRow_(sh, req.id);
    if (!found) throw new Error('not-found');
    [found.row[COL.originalUrl], found.row[COL.modifiedUrl]].forEach(function (u) {
      try { DriveApp.getFileById(fileIdFromUrl_(u)).setTrashed(true); } catch (e) { /* 이미 지워졌으면 넘어감 */ }
    });
    sh.deleteRow(found.index);
    return {};
  });
}

function approve_(req) {
  if (!isAdmin_(req.adminPw)) throw new Error('admin-only');
  const sh = sheet_();
  return withLock_(function () {
    const found = findRow_(sh, req.id);
    if (!found) throw new Error('not-found');
    sh.getRange(found.index, COL.approved + 1).setValue(true);
    return {};
  });
}

// 추천(하트): delta 가 1 이면 추천, -1 이면 추천 취소. 승인된 게임만, 0 아래로는 내려가지 않음
function like_(req) {
  const sh = sheet_();
  return withLock_(function () {
    const found = findRow_(sh, req.id);
    if (!found || !isApproved_(found.row)) throw new Error('not-found');
    const delta = Number(req.delta) >= 0 ? 1 : -1;
    const now = Math.max(0, (Number(found.row[COL.likes]) || 0) + delta);
    sh.getRange(found.index, COL.likes + 1).setValue(now);
    return { likes: now };
  });
}

function adminLogin_(req) {
  if (!isAdmin_(req.adminPw)) throw new Error('bad-admin');
  return {};
}
