/**
 * MÁY CHỦ LỚP HỌC CÔ SEOYANG (Google Apps Script + Google Sheet)
 * Cách dùng: dán toàn bộ file này vào Tiện ích mở rộng > Apps Script của một Google Sheet,
 * sửa 2 mã bên dưới, rồi Triển khai > Tuỳ chọn triển khai mới > Ứng dụng web
 * (Thực thi với tư cách: Tôi · Người có quyền truy cập: Bất kỳ ai).
 */
const TEACHER_CODE = 'GV2026';   // mã giáo viên (chỉ cô 黄阳 biết)
const CLASS_CODE   = 'SEOYANG';  // mã lớp phát cho học sinh

const H_ST  = ['Tên', 'Khoá', 'Mã máy', 'Vào lần đầu', 'Hoạt động gần nhất', 'Trạng thái'];
const H_SUB = ['ID', 'Tên', 'Bài', 'Điểm', 'Tổng', 'Thời gian làm (giây)', 'Nộp lúc', 'Chi tiết', 'Phần viết', 'Nhận xét', 'Phần nói'];
const FOLDER_NAME = 'Ghi âm lớp cô 黄阳';

/** Chạy hàm này 1 lần (chọn setup rồi bấm ▶ Chạy) để cấp quyền Google Sheet + Google Drive. */
function setup() { sh('HocSinh', H_ST); sh('BaiNop', H_SUB); folder(); }

function folder() {
  const p = PropertiesService.getScriptProperties(); const id = p.getProperty('folder');
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  const f = DriveApp.createFolder(FOLDER_NAME); p.setProperty('folder', f.getId()); return f;
}

function doGet() { return out({ ok: true, msg: 'Máy chủ lớp cô 黄阳 đang chạy 🌸' }); }

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const b = JSON.parse((e.postData && e.postData.contents) || '{}');
    const f = ACT[b.action];
    if (!f) return out({ ok: false, reason: 'Yêu cầu không hợp lệ' });
    return out(f(b));
  } catch (err) {
    return out({ ok: false, reason: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function out(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function sh(name, head) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let s = ss.getSheetByName(name);
  if (!s) { s = ss.insertSheet(name); s.appendRow(head); s.setFrozenRows(1); s.getRange(1, 1, 1, head.length).setFontWeight('bold'); }
  else if (s.getLastColumn() < head.length) { s.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold'); }
  return s;
}
function rows(s) { const v = s.getDataRange().getValues(); v.shift(); return v; }
function key(n) { return String(n || '').trim().toLowerCase().replace(/\s+/g, ' '); }
function isTeacher(b) { return String(b.tcode || '').trim().toUpperCase() === TEACHER_CODE.toUpperCase(); }
function ts(d) { const t = new Date(d).getTime(); return isNaN(t) ? 0 : t; }
function settings() {
  const p = PropertiesService.getScriptProperties();
  return { open: p.getProperty('open') !== '0', max: Number(p.getProperty('max') || 0), useRoster: p.getProperty('useRoster') === '1', roster: p.getProperty('roster') || '' };
}
function subObj(r) {
  const j = s => { try { return JSON.parse(s); } catch (e) { return []; } };
  return { id: String(r[0]), name: String(r[1]), lid: Number(r[2]), score: Number(r[3]), total: Number(r[4]), dur: Number(r[5]), at: ts(r[6]), detail: j(r[7]), writing: j(r[8]), comment: String(r[9] || ''), speak: j(r[10]) };
}
function findStudent(name) {
  const s = sh('HocSinh', H_ST); const v = rows(s); const k = key(name);
  const i = v.findIndex(r => r[1] === k);
  return { s, v, i, r: i >= 0 ? v[i] : null };
}

const ACT = {
  join(b) {
    const name = String(b.name || '').trim().replace(/\s+/g, ' ').slice(0, 40);
    if (!name) return { ok: false, deny: true, reason: 'Em nhập tên nhé' };
    if (String(b.code || '').trim().toUpperCase() !== CLASS_CODE.toUpperCase()) return { ok: false, deny: true, reason: 'Mã lớp chưa đúng rồi' };
    const st = settings(); const f = findStudent(name);
    if (f.r) {
      if (f.r[5] === 'Bị chặn') return { ok: false, deny: true, reason: 'Cô giáo đang tạm khoá tài khoản của em' };
      if (f.r[2] && b.device && f.r[2] !== b.device) return { ok: false, deny: true, reason: 'Tên này đang được dùng trên một máy khác. Em nhờ cô giáo bấm “Đổi máy” giúp nhé' };
      if (!f.r[2]) f.s.getRange(f.i + 2, 3).setValue(b.device || '');
      f.s.getRange(f.i + 2, 5).setValue(new Date());
      return { ok: true, name: f.r[0] };
    }
    if (!st.open) return { ok: false, deny: true, reason: 'Lớp đang đóng, em chờ cô giáo mở lớp nhé' };
    if (st.useRoster) {
      const list = st.roster.split('\n').map(key).filter(String);
      if (list.indexOf(key(name)) < 0) return { ok: false, deny: true, reason: 'Tên em chưa có trong danh sách lớp. Em nhập đúng họ tên như cô đã ghi nhé' };
    }
    if (st.max > 0 && f.v.filter(r => r[5] !== 'Bị chặn').length >= st.max) return { ok: false, deny: true, reason: 'Lớp đã đủ ' + st.max + ' học sinh rồi' };
    f.s.appendRow([name, key(name), b.device || '', new Date(), new Date(), 'Đang học']);
    return { ok: true, name: name };
  },
  submit(b) {
    const f = findStudent(b.name);
    if (!f.r) return { ok: false, reason: 'Em chưa vào lớp' };
    if (f.r[5] === 'Bị chặn') return { ok: false, reason: 'Tài khoản đang bị khoá' };
    if (f.r[2] && f.r[2] !== b.device) return { ok: false, reason: 'Bài được nộp từ máy khác với máy đã đăng ký' };
    f.s.getRange(f.i + 2, 5).setValue(new Date());
    const sub = b.sub || {}; const ss = sh('BaiNop', H_SUB);
    if (rows(ss).some(r => String(r[0]) === String(sub.id))) return { ok: true, dup: true };
    const speak = (sub.speak || []).slice(0, 10).map((x, k) => {
      const o = { show: String(x.show || ''), p: String(x.p || ''), m: String(x.m || '') };
      if (x.rec && x.rec.d && String(x.rec.d).length < 600000) {
        const mt = String(x.rec.m || 'audio/webm');
        const ext = /mp4|aac|m4a/.test(mt) ? 'm4a' : /ogg/.test(mt) ? 'ogg' : 'webm';
        const blob = Utilities.newBlob(Utilities.base64Decode(x.rec.d), mt, f.r[0] + ' - Bài ' + sub.lid + ' - ' + (k + 1) + ' ' + o.show + '.' + ext);
        const file = folder().createFile(blob);
        o.rec = { f: file.getId(), m: mt, s: Number(x.rec.s) || 0 };
      } else o.rec = null;
      return o;
    });
    ss.appendRow(["'" + sub.id, f.r[0], sub.lid, sub.score, sub.total, sub.dur, new Date(sub.at || Date.now()), JSON.stringify(sub.detail || []), JSON.stringify(sub.writing || []), '', JSON.stringify(speak)]);
    return { ok: true };
  },
  mine(b) {
    const k = key(b.name);
    return { ok: true, subs: rows(sh('BaiNop', H_SUB)).filter(r => key(r[1]) === k).map(subObj) };
  },
  teacher(b) {
    if (!isTeacher(b)) return { ok: false, reason: 'Sai mã giáo viên' };
    return {
      ok: true, settings: settings(),
      students: rows(sh('HocSinh', H_ST)).map(r => ({ name: String(r[0]), first: ts(r[3]), last: ts(r[4]), status: String(r[5]) })),
      subs: rows(sh('BaiNop', H_SUB)).map(subObj)
    };
  },
  settings(b) {
    if (!isTeacher(b)) return { ok: false, reason: 'Sai mã giáo viên' };
    PropertiesService.getScriptProperties().setProperties({
      open: b.open ? '1' : '0', max: String(Math.max(0, Number(b.max) || 0)),
      useRoster: b.useRoster ? '1' : '0', roster: String(b.roster || '').slice(0, 8000)
    });
    return { ok: true, settings: settings() };
  },
  student(b) {
    if (!isTeacher(b)) return { ok: false, reason: 'Sai mã giáo viên' };
    const f = findStudent(b.name);
    if (!f.r) return { ok: false, reason: 'Không tìm thấy học sinh' };
    if (b.op === 'block') f.s.getRange(f.i + 2, 6).setValue('Bị chặn');
    else if (b.op === 'unblock') f.s.getRange(f.i + 2, 6).setValue('Đang học');
    else if (b.op === 'device') f.s.getRange(f.i + 2, 3).setValue('');
    else if (b.op === 'remove') f.s.deleteRow(f.i + 2);
    else return { ok: false, reason: 'Thao tác không hợp lệ' };
    return { ok: true };
  },
  audio(b) {
    if (!isTeacher(b)) return { ok: false, reason: 'Sai mã giáo viên' };
    const fid = PropertiesService.getScriptProperties().getProperty('folder');
    let file; try { file = DriveApp.getFileById(String(b.id)); } catch (e) { return { ok: false, reason: 'Không tìm thấy bản ghi' }; }
    const ps = file.getParents(); let inside = false;
    while (ps.hasNext()) if (ps.next().getId() === fid) inside = true;
    if (!inside) return { ok: false, reason: 'Bản ghi không thuộc lớp này' };
    const blob = file.getBlob();
    return { ok: true, m: blob.getContentType(), d: Utilities.base64Encode(blob.getBytes()) };
  },
  comment(b) {
    if (!isTeacher(b)) return { ok: false, reason: 'Sai mã giáo viên' };
    const s = sh('BaiNop', H_SUB); const v = rows(s);
    const i = v.findIndex(r => String(r[0]) === String(b.id));
    if (i < 0) return { ok: false, reason: 'Không tìm thấy bài' };
    s.getRange(i + 2, 10).setValue(String(b.comment || '').slice(0, 2000));
    return { ok: true };
  }
};
