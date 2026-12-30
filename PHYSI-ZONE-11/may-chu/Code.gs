/* =====================================================================
   PHYSI-ZONE 11 – Máy chủ dữ liệu (Google Apps Script gắn với Google Sheet)
   1) Đổi mật khẩu giáo viên ở dòng dưới (dùng cho lần đầu; sau đó đổi trong app).
   2) Triển khai > Tùy chọn triển khai mới > Ứng dụng web:
      Thực thi với tư cách: Tôi; Người có quyền truy cập: Bất kỳ ai.
   3) Sao chép URL /exec, dán vào BACKEND_URL trong index.html.
   ===================================================================== */
var TEACHER_PASS = 'doi-mat-khau-nay';

function doGet() {
  return ContentService.createTextOutput('PHYSI-ZONE 11: máy chủ đang chạy.');
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  var out;
  try {
    lock.waitLock(60000);
    var req = JSON.parse(e.postData.contents);
    var st = new SheetStore();
    var data = CORE.handle(st, req);
    st.flush();
    out = { data: data };
  } catch (err) {
    out = { error: String(err && err.message || err) };
  } finally {
    try { lock.releaseLock(); } catch (x) {}
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

/* Lưu dạng khoá – giá trị trong trang tính "data"; giá trị dài được chia nhiều ô. */
function SheetStore() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  this.sh = ss.getSheetByName('data') || ss.insertSheet('data');
  var v = this.sh.getDataRange().getValues();
  this.rows = {}; this.cache = {}; this.dirty = {}; this.last = 0;
  for (var i = 0; i < v.length; i++) {
    var k = String(v[i][0] || '');
    if (!k) continue;
    this.rows[k] = i + 1; this.last = i + 1;
    this.cache[k] = v[i].slice(1).map(function (c) { return String(c).replace(/^~/, ''); }).join('');
  }
  if (v.length && !v[0][0]) this.last = Math.max(this.last, 0);
  this.demo = false; this.defaultPass = TEACHER_PASS;
}
SheetStore.prototype.get = function (k) { var s = this.cache[k]; return s ? JSON.parse(s) : null; };
SheetStore.prototype.set = function (k, val) { this.cache[k] = JSON.stringify(val); this.dirty[k] = true; };
SheetStore.prototype.keys = function (p) { var c = this.cache; return Object.keys(c).filter(function (k) { return k.indexOf(p) === 0 && c[k]; }); };
SheetStore.prototype.now = function () { return Date.now(); };
SheetStore.prototype.flush = function () {
  var CH = 40000;
  for (var k in this.dirty) {
    var s = this.cache[k], parts = [k];
    for (var i = 0; i < s.length; i += CH) parts.push('~' + s.substring(i, i + CH));
    var row = this.rows[k];
    if (!row) { row = ++this.last; this.rows[k] = row; }
    var lc = this.sh.getLastColumn();
    if (lc > 1) this.sh.getRange(row, 2, 1, lc - 1).clearContent();
    this.sh.getRange(row, 1, 1, parts.length).setNumberFormat('@').setValues([parts]);
  }
};

/* ===== CORE: logic dùng chung cho chế độ thử (trình duyệt) và Google Apps Script ===== */
var CORE = (function () {
  var PTS = { mc: 0.5, tf: 0.25, sa: 0.5 };
  var NEED = { mc: 10, tf: 2, sa: 6 };
  /* Hai dạng phiếu: 'on' = phiếu ôn bài (18 câu, 20 phút); 'tn' = đề theo cấu trúc thi tốt nghiệp THPT từ 2025 (28 câu, 50 phút) */
  var FMT = {
    on: { NEED: NEED, PTS: PTS, total: 18, minutes: 20, levels: ['B', 'H'], name: 'Phiếu ôn bài' },
    tn: { NEED: { mc: 18, tf: 4, sa: 6 }, PTS: { mc: 0.25, tf: 0, sa: 0.25 }, TF: [0, 0.1, 0.25, 0.5, 1], total: 28, minutes: 50, levels: ['B', 'H', 'V'], name: 'Đề theo cấu trúc thi tốt nghiệp THPT' },
    /* Đề 3 mức độ theo từng bài SGK (mỗi đề 10 điểm) */
    tb: { NEED: { mc: 12, tf: 2, sa: 4 }, PTS: { mc: 0.5, tf: 0.25, sa: 0.5 }, total: 18, minutes: 20, levels: ['B', 'H', 'V'], name: 'Đề mức Trung bình', rec: { B: 12, H: 6, V: 0 } },
    kha: { NEED: { mc: 10, tf: 3, sa: 6 }, PTS: { mc: 0.4, tf: 0, sa: 0.5 }, TF: [0, 0.1, 0.25, 0.5, 1], total: 19, minutes: 30, levels: ['B', 'H', 'V'], name: 'Đề mức Khá', rec: { B: 3, H: 10, V: 6 } },
    gioi: { NEED: { mc: 8, tf: 4, sa: 8 }, PTS: { mc: 0.25, tf: 0, sa: 0.5 }, TF: [0, 0.1, 0.25, 0.5, 1], total: 20, minutes: 45, levels: ['B', 'H', 'V'], name: 'Đề mức Giỏi', rec: { B: 1, H: 8, V: 11 } }
  };
  function fmtOf(p) { return FMT[p && FMT[p.fmt] ? p.fmt : 'on']; }
  var BOOK = 'https://nguyenthithuandhsphn-tech.github.io/Song_11/';
  var CHAPS = [
    { n: 1, tab: 'Chương I', sub: 'Dao động', name: 'Chương I. Dao động', lessons: [
      'Bài 1. Dao động điều hoà',
      'Bài 2. Mô tả dao động điều hoà',
      'Bài 3. Vận tốc, gia tốc trong dao động điều hoà',
      'Bài 4. Bài tập về dao động điều hoà',
      'Bài 5. Động năng. Thế năng. Sự chuyển hoá năng lượng trong dao động điều hoà',
      'Bài 6. Dao động tắt dần. Dao động cưỡng bức. Hiện tượng cộng hưởng',
      'Bài 7. Bài tập về sự chuyển hoá năng lượng trong dao động điều hoà',
      'Ôn tập Chương I. Dao động'] },
    { n: 2, tab: 'Chương II', sub: 'Sóng', name: 'Chương II. Sóng', lessons: [
      'Bài 8. Mô tả sóng',
      'Bài 9. Sóng ngang. Sóng dọc. Sự truyền năng lượng của sóng cơ',
      'Bài 10. Thực hành: Đo tần số của sóng âm',
      'Bài 11. Sóng điện từ',
      'Bài 12. Giao thoa sóng',
      'Bài 13. Sóng dừng',
      'Bài 14. Bài tập về sóng',
      'Bài 15. Thực hành: Đo tốc độ truyền âm',
      'Luyện tập Chương II. Sóng',
      'Ôn tập Chương II. Sóng'] },
    { n: 3, tab: 'Học kì I', sub: 'Đề TN · Chương I + II', name: 'Ôn tập học kì I (Chương I, II)', fmt: 'tn', lessons: [
      'Ôn tập học kì I – Đề 1 (cấu trúc đề thi TN THPT)',
      'Ôn tập học kì I – Đề 2 (cấu trúc đề thi TN THPT)'] },
    { n: 4, tab: 'Chương III', sub: 'Điện trường', name: 'Chương III. Điện trường', lessons: [
      'Bài 16. Lực tương tác giữa các điện tích',
      'Bài 17. Khái niệm điện trường',
      'Bài 18. Điện trường đều',
      'Bài 19. Thế năng điện',
      'Bài 20. Điện thế',
      'Bài 21. Tụ điện',
      'Ôn tập Chương III. Điện trường'] },
    { n: 5, tab: 'Chương IV', sub: 'Dòng điện. Mạch điện', name: 'Chương IV. Dòng điện. Mạch điện', lessons: [
      'Bài 22. Cường độ dòng điện',
      'Bài 23. Điện trở. Định luật Ohm',
      'Bài 24. Nguồn điện',
      'Bài 25. Năng lượng và công suất điện',
      'Bài 26. Thực hành: Đo suất điện động và điện trở trong của pin điện hoá',
      'Ôn tập Chương IV. Dòng điện. Mạch điện'] },
    { n: 6, tab: 'Học kì II', sub: 'Đề TN · Chương III + IV', name: 'Ôn tập học kì II (Chương III, IV)', fmt: 'tn', lessons: [
      'Ôn tập học kì II – Đề 1 (cấu trúc đề thi TN THPT)',
      'Ôn tập học kì II – Đề 2 (cấu trúc đề thi TN THPT)'] }
  ];
  var PLAN = [];
  CHAPS.forEach(function (ch) { ch.lessons.forEach(function (l) { PLAN.push({ id: PLAN.length + 1, chap: ch.n, fmt: ch.fmt || 'on', lesson: l }); }); });
  var N = PLAN.length; /* 35 phiếu */
  var LESSONS = PLAN.map(function (x) { return x.lesson; });
  /* Bộ đề 3 mức độ cho từng bài SGK: số phiếu 101, 102, 103 (Bài 1) … 176, 177, 178 (Bài 26) */
  var TIERS = [
    { k: 'tb', name: 'Trung bình' },
    { k: 'kha', name: 'Khá' },
    { k: 'gioi', name: 'Giỏi' }
  ];
  var BAI = [];
  CHAPS.forEach(function (ch) { if (ch.fmt) return; ch.lessons.forEach(function (l) { var m = /^Bài (\d+)\./.exec(l); if (m) BAI.push({ n: +m[1], chap: ch.n, lesson: l }); }); });
  var T0 = 100, TN = BAI.length * 3;
  function tierPlan(id) {
    var k = id - T0 - 1; if (!(k >= 0 && k < TN)) return null;
    var b = BAI[Math.floor(k / 3)], t = TIERS[k % 3];
    return { id: id, chap: b.chap, fmt: t.k, tier: t.k, bai: b.n, lesson: b.lesson + ' – Đề ' + t.name };
  }
  function tierOf(k) { return TIERS.filter(function (t) { return t.k === k; })[0]; }

  function code(n) {
    var c = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789', s = '';
    for (var i = 0; i < n; i++) s += c.charAt(Math.floor(Math.random() * c.length));
    return s;
  }
  function norm(s) { return String(s == null ? '' : s).trim().toUpperCase(); }
  function clone(o) { return JSON.parse(JSON.stringify(o)); }

  function seed(st, demo) {
    if (!st.get('settings')) st.set('settings', { matrix: { B: 11, H: 7 }, missing: 'zero', showKey: true, pass: st.defaultPass || '1234' });
    var s0 = st.get('settings');
    if (s0.teacher === undefined || s0.school === undefined) {
      if (s0.teacher === undefined) s0.teacher = 'Nguyễn Thị Thuận';
      if (s0.school === undefined) s0.school = 'Trường THPT Gia Viễn B';
      st.set('settings', s0);
    }
    if (!st.get('classes')) {
      var cls = ['11A1', '11A4', '11A5', '11A6'].map(function (n) {
        return { id: code(6), name: n, code: n + '-' + code(3), students: [], comments: {} };
      });
      if (demo) cls[0].students = [
        { stt: 1, name: 'Nguyễn Văn An (HS thử)', code: 'HS01' },
        { stt: 2, name: 'Trần Thị Bình (HS thử)', code: 'HS02' },
        { stt: 3, name: 'Lê Minh Châu (HS thử)', code: 'HS03' }
      ];
      st.set('classes', cls);
    }
    migrate(st);
    for (var i = 1; i <= N; i++) {
      var pi = st.get('phieu:' + i);
      if (!pi) st.set('phieu:' + i, newPhieu(i));
      else if (pi.chap !== PLAN[i - 1].chap || (pi.fmt || 'on') !== PLAN[i - 1].fmt) { pi.chap = PLAN[i - 1].chap; pi.fmt = PLAN[i - 1].fmt; st.set('phieu:' + i, pi); }
    }
    for (i = T0 + 1; i <= T0 + TN; i++) if (!st.get('phieu:' + i)) st.set('phieu:' + i, newTier(i));
  }
  function newTier(id) {
    var t = tierPlan(id);
    return { id: id, chap: t.chap, fmt: t.fmt, tier: t.tier, bai: t.bai, lesson: t.lesson, book: BOOK, minutes: FMT[t.fmt].minutes, approved: false,
      questions: (typeof BANK !== 'undefined' && BANK[id]) ? clone(BANK[id]) : [], open: {}, source: 'A' };
  }
  function newPhieu(i) {
    return { id: i, chap: PLAN[i - 1].chap, fmt: PLAN[i - 1].fmt, lesson: PLAN[i - 1].lesson, book: BOOK, minutes: FMT[PLAN[i - 1].fmt].minutes,
      approved: false, questions: (typeof BANK !== 'undefined' && BANK[i]) ? clone(BANK[i]) : [], open: {} };
  }
  /* Bản cũ: phiếu 1–10 là Chương II. Chuyển sang số 9–18, giữ nguyên bài làm và vinh danh. */
  function migrate(st) {
    var s0 = st.get('settings');
    if (s0.ver >= 3) return;
    if (s0.ver === 2) { shift(st, 19, 31, 2); s0.ver = 3; st.set('settings', s0); return; }
    var p1 = st.get('phieu:1');
    if (p1 && !p1.chap) {
      var cls = st.get('classes') || [], SH = 8, i;
      for (i = 10; i >= 1; i--) {
        var p = st.get('phieu:' + i); if (!p) continue;
        p.id = i + SH; p.chap = 2; delete p.week; st.set('phieu:' + (i + SH), p);
        cls.forEach(function (c) {
          var k = 'sub:' + c.id + ':' + i, v = st.get(k);
          st.set('sub:' + c.id + ':' + (i + SH), v || {});
          if (i <= SH) st.set(k, {});
        });
      }
      for (i = 1; i <= SH; i++) st.set('phieu:' + i, newPhieu(i));
      cls.forEach(function (c) {
        var hs = st.get('honor:' + c.id); if (!hs) return;
        hs.forEach(function (h) { if (typeof h.scope === 'number') { h.scope += SH; h.id = 'p' + h.scope; } });
        st.set('honor:' + c.id, hs);
      });
    }
    s0.ver = 3; st.set('settings', s0);
  }
  /* Dời phiếu a..b đi d số (chèn phiếu ôn tập học kì), giữ bài làm và vinh danh. */
  function shift(st, a, b, d) {
    var cls = st.get('classes') || [], i;
    for (i = b; i >= a; i--) {
      var p = st.get('phieu:' + i); if (!p) continue;
      p.id = i + d; st.set('phieu:' + (i + d), p);
      cls.forEach(function (c) { var k = 'sub:' + c.id + ':' + i; st.set('sub:' + c.id + ':' + (i + d), st.get(k) || {}); if (i < a + d) st.set(k, {}); });
    }
    for (i = a; i < a + d; i++) st.set('phieu:' + i, newPhieu(i));
    cls.forEach(function (c) {
      var hs = st.get('honor:' + c.id); if (!hs) return;
      hs.forEach(function (h) { if (typeof h.scope === 'number' && h.scope >= a) { h.scope += d; h.id = 'p' + h.scope; } });
      st.set('honor:' + c.id, hs);
    });
  }

  /* Đề giáo viên tạo thêm: số phiếu từ N + 1 trở đi, danh sách lưu ở khoá 'extras'. */
  function extras(st) { return st.get('extras') || []; }
  function allPhieu(st) {
    var a = [], i; for (i = 1; i <= N; i++) a.push(st.get('phieu:' + i));
    for (i = T0 + 1; i <= T0 + TN; i++) { var t = st.get('phieu:' + i); if (t) a.push(t); }
    extras(st).forEach(function (id) { var p = st.get('phieu:' + id); if (p) a.push(p); });
    return a;
  }
  function isExtra(st, id) { return extras(st).indexOf(id) >= 0; }
  function fixMeta(st, p) {
    if (p.id >= 1 && p.id <= N) { p.chap = PLAN[p.id - 1].chap; p.fmt = PLAN[p.id - 1].fmt; return true; }
    var tp = tierPlan(p.id); if (tp) { p.chap = tp.chap; p.fmt = tp.fmt; p.tier = tp.tier; p.bai = tp.bai; return true; }
    if (isExtra(st, p.id)) { var o = st.get('phieu:' + p.id) || {}; p.chap = o.chap; p.fmt = o.fmt; p.extra = true; return true; }
    return false;
  }

  /* ----- Kiểm tra phiếu ----- */
  function validate(p, matrix) {
    var errs = [], cnt = { mc: 0, tf: 0, sa: 0 }, lv = { B: 0, H: 0, V: 0 }, F = fmtOf(p), NEED = F.NEED, LVS = F.levels;
    (p.questions || []).forEach(function (q, i) {
      var n = 'Câu ' + (i + 1);
      cnt[q.type] = (cnt[q.type] || 0) + 1;
      if (LVS.indexOf(q.level) >= 0) lv[q.level]++; else errs.push(n + ': chưa có mức độ' + (LVS.length > 2 ? ' (Biết, Hiểu hoặc Vận dụng).' : ' (Biết hoặc Hiểu).'));
      if (!String(q.text || '').trim()) errs.push(n + ': chưa có nội dung.');
      if (q.type === 'mc') {
        if (!q.options || q.options.length !== 4 || q.options.some(function (o) { return !String(o).trim(); })) errs.push(n + ': cần đủ 4 phương án A, B, C, D.');
        if (!(q.key >= 0 && q.key <= 3)) errs.push(n + ': chưa có đáp án.');
      } else if (q.type === 'tf') {
        if (!q.statements || q.statements.length !== 4 || q.statements.some(function (o) { return !String(o).trim(); })) errs.push(n + ': cần đủ 4 ý a, b, c, d.');
        if (!q.key || q.key.length !== 4 || q.key.some(function (k) { return k !== true && k !== false; })) errs.push(n + ': chưa đủ đáp án Đ/S cho 4 ý.');
      } else if (q.type === 'sa') {
        if (!isFinite(parseNum(q.key))) errs.push(n + ': đáp án phải là một số.');
      }
    });
    if (cnt.mc !== NEED.mc) errs.push('Phần I cần ' + NEED.mc + ' câu trắc nghiệm nhiều lựa chọn (đang có ' + cnt.mc + ').');
    if (cnt.tf !== NEED.tf) errs.push('Phần II cần ' + NEED.tf + ' câu Đúng/Sai (đang có ' + cnt.tf + ').');
    if (cnt.sa !== NEED.sa) errs.push('Phần III cần ' + NEED.sa + ' câu trả lời ngắn (đang có ' + cnt.sa + ').');
    if (matrix && F === FMT.on && (lv.B !== matrix.B || lv.H !== matrix.H)) errs.push('Ma trận yêu cầu ' + matrix.B + ' Biết – ' + matrix.H + ' Hiểu (đang có ' + lv.B + ' Biết – ' + lv.H + ' Hiểu).');
    return { ok: errs.length === 0, errs: errs, cnt: cnt, lv: lv, need: NEED, total: F.total, tn: F !== FMT.on, rec: F.rec || null, F: F };
  }

  /* ----- Chấm điểm ----- */
  function parseNum(v) {
    if (typeof v === 'number') return v;
    var s = String(v == null ? '' : v).trim().replace(/\s/g, '').replace(',', '.');
    if (!/^[-+]?(\d+\.?\d*|\.\d+)(e[-+]?\d+)?$/i.test(s)) return NaN;
    return parseFloat(s);
  }
  function decimals(v) { var s = String(v).replace(',', '.'); var i = s.indexOf('.'); return i < 0 ? 0 : s.length - i - 1; }
  function saOk(ans, key, tol) {
    var a = parseNum(ans), k = parseNum(key);
    if (!isFinite(a) || !isFinite(k)) return false;
    if (tol) return Math.abs(a - k) <= Math.abs(tol) + 1e-9;
    var d = decimals(key), f = Math.pow(10, d);
    return Math.round(a * f) === Math.round(k * f);
  }
  function grade(p, answers) {
    var total = 0, detail = {}, F = fmtOf(p), PTS = F.PTS;
    p.questions.forEach(function (q) {
      var a = answers ? answers[q.id] : undefined, d;
      if (q.type === 'mc') { var ok = a === q.key; d = { ok: ok, pts: ok ? PTS.mc : 0, a: a }; }
      else if (q.type === 'tf') {
        var items = [0, 1, 2, 3].map(function (i) { return a && (a[i] === true || a[i] === false) ? a[i] === q.key[i] : false; });
        var c = items.filter(Boolean).length; d = { ok: c === 4, n: c, items: items, pts: F.TF ? F.TF[c] : c * PTS.tf, a: a };
      } else { var ok2 = a != null && a !== '' && saOk(a, q.key, q.tol); d = { ok: ok2, pts: ok2 ? PTS.sa : 0, a: a }; }
      detail[q.id] = d; total += d.pts;
    });
    return { score: Math.round(total * 100) / 100, detail: detail };
  }

  function publicQ(q) {
    var o = { id: q.id, type: q.type, text: q.text, level: q.level };
    if (q.type === 'mc') o.options = q.options;
    if (q.type === 'tf') o.statements = q.statements;
    if (q.img) o.img = q.img;
    return o;
  }

  function findStudent(st, clsCode, stCode) {
    var cls = st.get('classes') || [];
    var c = cls.filter(function (x) { return norm(x.code) === norm(clsCode); })[0];
    if (!c) throw new Error('Không tìm thấy lớp có mã "' + clsCode + '".');
    var s = c.students.filter(function (x) { return norm(x.code) === norm(stCode); })[0];
    if (!s) throw new Error('Mã học sinh không có trong danh sách lớp ' + c.name + '.');
    return { c: c, s: s };
  }

  function stateFor(p, c, settings, sub, now) {
    if (!p.approved || !p.open || !p.open[c.id]) return 'hidden';
    if (sub && sub.submittedAt) return 'done';
    var due = p.assign && p.assign[c.id] && p.assign[c.id].due;
    if (p.open[c.id] === 'open' && !(due && now > due)) return 'open';
    if (settings.missing === 'makeup') return 'makeup';
    return 'closed';
  }

  function review(p, sub, showKey) {
    return {
      score: sub.score, submittedAt: sub.submittedAt, detail: sub.detail, showKey: !!showKey,
      questions: p.questions.map(function (q) {
        var o = publicQ(q);
        if (showKey) { o.key = q.key; o.explain = q.explain; if (q.warn) o.warn = q.warn; }
        return o;
      })
    };
  }

  function auth(st, pass) {
    var s = st.get('settings');
    if (!pass || String(pass) !== String(s.pass)) throw new Error('Mật khẩu giáo viên không đúng.');
  }

  function handle(st, req) {
    var a = req.action, s, c, p, sub, subs, key, f;
    seed(st, st.demo);
    var settings = st.get('settings');
    if (a === 'ping') return { ok: true };
    if (a === 'visit') {
      var sv = st.get('stats') || { total: 0, days: {} }, day = String(req.day || '').slice(0, 10);
      if (req.count) {
        sv.total++; if (day) sv.days[day] = (sv.days[day] || 0) + 1;
        var ks = Object.keys(sv.days).sort(); while (ks.length > 60) delete sv.days[ks.shift()];
        st.set('stats', sv);
      }
      return { total: sv.total, today: sv.days[day] || 0 };
    }
    if (a.indexOf('t.') === 0) auth(st, req.pass);

    switch (a) {
      case 't.load':
        var out = { settings: clone(settings), classes: st.get('classes'), phieu: allPhieu(st), subs: {} };
        delete out.settings.pass;
        st.keys('sub:').forEach(function (k) { out.subs[k] = st.get(k); });
        out.honors = {}; st.keys('honor:').forEach(function (k) { out.honors[k.slice(6)] = st.get(k); });
        return out;
      case 't.importAll':
        if (req.classes) st.set('classes', req.classes);
        if (req.settings) { ['matrix', 'missing', 'showKey', 'honorP', 'honorT', 'teacher', 'school'].forEach(function (k) { if (req.settings[k] !== undefined) settings[k] = req.settings[k]; }); st.set('settings', settings); }
        (req.phieu || []).forEach(function (x) {
          if (!x || !(x.id >= 1)) return;
          if (!fixMeta(st, x)) { var e2 = extras(st); e2.push(x.id); st.set('extras', e2); x.extra = true; }
          if (x.approved && !validate(x, settings.matrix).ok) x.approved = false;
          st.set('phieu:' + x.id, x);
        });
        return { ok: true };
      case 't.saveClasses':
        st.set('classes', req.classes); return { ok: true };
      case 't.savePhieu':
        p = req.phieu;
        if (!fixMeta(st, p)) throw new Error('Số phiếu không hợp lệ.');
        delete p.week;
        if (p.approved && !validate(p, settings.matrix).ok) p.approved = false;
        st.set('phieu:' + p.id, p); return { ok: true, phieu: p };
      case 't.addPhieu':
        var ch = CHAPS.filter(function (x) { return x.n === +req.chap; })[0];
        if (!ch) throw new Error('Chương không hợp lệ.');
        var fm = req.fmt === 'tn' ? 'tn' : 'on', ex = extras(st), nid = Math.max.apply(null, [N].concat(ex)) + 1;
        if (nid > T0 && nid <= T0 + TN) nid = T0 + TN + 1;
        p = { id: nid, chap: ch.n, fmt: fm, extra: true, lesson: String(req.lesson || '').trim() || ('Đề ôn tập bổ sung – ' + ch.name), book: BOOK,
          minutes: +req.minutes || FMT[fm].minutes, approved: false, questions: [], open: {}, source: 'B' };
        ex.push(nid); st.set('extras', ex); st.set('phieu:' + nid, p);
        return { ok: true, phieu: p };
      case 't.delPhieu':
        var did = +req.id;
        if (!isExtra(st, did)) throw new Error('Chỉ xoá được đề giáo viên tạo thêm.');
        var used = st.keys('sub:').some(function (k) { return k.split(':')[2] === String(did) && Object.keys(st.get(k) || {}).length; });
        if (used) throw new Error('Đề đã có học sinh làm, không xoá được. Hãy đóng đề với các lớp.');
        st.set('extras', extras(st).filter(function (x) { return x !== did; })); st.set('phieu:' + did, null);
        return { ok: true };
      case 't.saveSettings':
        var ns = req.settings; ns.pass = req.newPass ? String(req.newPass) : settings.pass; ns.ver = settings.ver;
        st.set('settings', ns); return { ok: true };
      case 't.resetSub':
        key = 'sub:' + req.classId + ':' + req.pid; subs = st.get(key) || {};
        delete subs[norm(req.code)]; st.set(key, subs); return { ok: true };

      case 't.publishHonor':
        key = 'honor:' + req.classId; var hs = (st.get(key) || []).filter(function (h) { return h.id !== req.honor.id; });
        hs.unshift(req.honor); st.set(key, hs.slice(0, 30)); return { ok: true, honors: hs.slice(0, 30) };
      case 't.delHonor':
        key = 'honor:' + req.classId; st.set(key, (st.get(key) || []).filter(function (h) { return h.id !== req.id; })); return { ok: true };

      case 's.login':
        f = findStudent(st, req.cls, req.code); c = f.c; s = f.s;
        var list = allPhieu(st).map(function (p) {
          var sb = (st.get('sub:' + c.id + ':' + p.id) || {})[norm(s.code)];
          var stt = stateFor(p, c, settings, sb, st.now());
          if (stt === 'hidden') return { id: p.id, chap: p.chap, tier: p.tier, bai: p.bai, lesson: p.lesson, state: 'hidden' };
          return { id: p.id, chap: p.chap, tier: p.tier, bai: p.bai, fmt: p.fmt || 'on', n: (p.questions || []).length, lesson: p.lesson, book: p.book, minutes: p.minutes, state: stt, due: p.assign && p.assign[c.id] ? p.assign[c.id].due || null : null,
            score: sb && sb.submittedAt ? sb.score : null, startedAt: sb ? sb.startedAt : null };
        }).filter(Boolean);
        return { student: s, cls: { id: c.id, name: c.name, code: c.code }, list: list, missing: settings.missing, honors: st.get('honor:' + c.id) || [] };

      case 's.start':
        f = findStudent(st, req.cls, req.code); c = f.c; s = f.s;
        p = st.get('phieu:' + req.pid); key = 'sub:' + c.id + ':' + p.id; subs = st.get(key) || {};
        sub = subs[norm(s.code)];
        var stt2 = stateFor(p, c, settings, sub, st.now());
        if (stt2 === 'done') throw new Error('Em đã nộp phiếu này.');
        if (stt2 !== 'open' && stt2 !== 'makeup') throw new Error('Phiếu chưa mở hoặc đã đóng.');
        if (!sub) { sub = { startedAt: st.now(), makeup: stt2 === 'makeup' }; subs[norm(s.code)] = sub; st.set(key, subs); }
        return { phieu: { id: p.id, lesson: p.lesson, book: p.book, minutes: p.minutes, fmt: p.fmt || 'on' }, questions: p.questions.map(publicQ), startedAt: sub.startedAt, now: st.now() };

      case 's.submit':
        f = findStudent(st, req.cls, req.code); c = f.c; s = f.s;
        p = st.get('phieu:' + req.pid); key = 'sub:' + c.id + ':' + p.id; subs = st.get(key) || {};
        sub = subs[norm(s.code)];
        if (!sub) throw new Error('Em chưa bắt đầu phiếu này.');
        if (sub.submittedAt) return review(p, sub, settings.showKey);
        var g = grade(p, req.answers || {});
        sub.submittedAt = st.now(); sub.score = g.score; sub.detail = g.detail;
        sub.late = sub.submittedAt - sub.startedAt > (p.minutes * 60 + 120) * 1000;
        subs[norm(s.code)] = sub; st.set(key, subs);
        return review(p, sub, settings.showKey);

      case 's.result':
        f = findStudent(st, req.cls, req.code); c = f.c; s = f.s;
        p = st.get('phieu:' + req.pid);
        sub = (st.get('sub:' + c.id + ':' + p.id) || {})[norm(s.code)];
        if (!sub || !sub.submittedAt) throw new Error('Chưa có kết quả.');
        return review(p, sub, settings.showKey);
    }
    throw new Error('Yêu cầu không hợp lệ: ' + a);
  }

  return { handle: handle, validate: validate, grade: grade, parseNum: parseNum, PTS: PTS, NEED: NEED, LESSONS: LESSONS, CHAPS: CHAPS, PLAN: PLAN, TIERS: TIERS, BAI: BAI, T0: T0, TN: TN, tierPlan: tierPlan, tierOf: tierOf, FMT: FMT, fmtOf: fmtOf, N: N, BOOK: BOOK, norm: norm, code: code };
})();
/* ===== HẾT CORE ===== */

/* ===== NGÂN HÀNG CÂU HỎI CLAUDE ĐỀ XUẤT (Chế độ A) ===== */
var BANK = {
  9: [
    { id: 'p1q1', type: 'mc', level: 'B', text: 'Sóng cơ là',
      options: ['dao động của mọi điểm trong một môi trường.', 'những biến dạng cơ lan truyền trong một môi trường đàn hồi.', 'chuyển động của các phần tử môi trường ra xa nguồn sóng.', 'sự truyền chuyển động thẳng đều trong một môi trường.'],
      key: 1, explain: 'Theo SGK: sóng cơ là những biến dạng cơ lan truyền trong môi trường đàn hồi.' },
    { id: 'p1q2', type: 'mc', level: 'B', text: 'Hai nguyên nhân tạo nên sóng cơ truyền trong một môi trường là',
      options: ['nguồn dao động tác dụng lên môi trường và lực liên kết giữa các phần tử môi trường.', 'trọng lực và lực đẩy Archimedes tác dụng lên các phần tử môi trường.', 'nguồn dao động và lực ma sát giữa các phần tử môi trường.', 'áp suất khí quyển và lực liên kết giữa các phần tử môi trường.'],
      key: 0, explain: 'Nguồn dao động từ bên ngoài tác dụng lên môi trường và lực liên kết giữa các phần tử làm dao động được truyền đi.' },
    { id: 'p1q3', type: 'mc', level: 'B', text: 'Bước sóng $\\lambda$ là',
      options: ['quãng đường mỗi phần tử môi trường đi được trong một chu kì.', 'quãng đường sóng truyền được trong một giây.', 'quãng đường sóng truyền được trong một chu kì.', 'khoảng cách từ nguồn sóng đến vị trí biên.'],
      key: 2, explain: 'Bước sóng là quãng đường sóng truyền được trong một chu kì: $\\lambda = vT$.' },
    { id: 'p1q4', type: 'mc', level: 'B', text: 'Gọi $v$ là tốc độ truyền sóng, $T$ là chu kì và $f$ là tần số của sóng. Hệ thức đúng là',
      options: ['$\\lambda = vT = \\dfrac{v}{f}$', '$\\lambda = \\dfrac{v}{T} = vf$', '$\\lambda = \\dfrac{T}{v} = \\dfrac{1}{vf}$', '$\\lambda = \\dfrac{f}{v} = vT$'],
      key: 0, explain: '$\\lambda = vT$ và $T = \\dfrac{1}{f}$ nên $\\lambda = \\dfrac{v}{f}$.' },
    { id: 'p1q5', type: 'mc', level: 'B', text: 'Trong hệ SI, đơn vị của cường độ sóng là',
      options: ['J/m²', 'W/m', 'W/m²', 'N/m²'],
      key: 2, explain: '$I = \\dfrac{E}{S\\,\\Delta t}$ nên đơn vị là J/(s·m²) = W/m².' },
    { id: 'p1q6', type: 'mc', level: 'B', text: 'Biên độ sóng là',
      options: ['quãng đường sóng truyền được trong một chu kì.', 'độ dịch chuyển lớn nhất của phần tử sóng khỏi vị trí cân bằng.', 'khoảng cách giữa hai đỉnh sóng liên tiếp.', 'tốc độ lớn nhất của phần tử sóng.'],
      key: 1, explain: 'Biên độ sóng là độ dịch chuyển lớn nhất của phần tử sóng khỏi vị trí cân bằng.' },
    { id: 'p1q7', type: 'mc', level: 'B', text: 'Tốc độ truyền sóng cơ phụ thuộc vào',
      options: ['tần số dao động của nguồn sóng.', 'biên độ dao động của nguồn sóng.', 'tính chất của môi trường truyền sóng.', 'năng lượng của nguồn sóng.'],
      key: 2, explain: 'Tốc độ truyền sóng chỉ phụ thuộc vào tính chất của môi trường, không phụ thuộc tần số của nguồn.' },
    { id: 'p1q8', type: 'mc', level: 'H', text: 'Một nguồn sóng tạo sóng truyền trong một môi trường. Nếu tăng tần số dao động của nguồn lên 2 lần thì bước sóng',
      options: ['tăng 2 lần.', 'giảm 2 lần.', 'không đổi.', 'tăng 4 lần.'],
      key: 1, explain: 'Cùng môi trường nên $v$ không đổi; $\\lambda = \\dfrac{v}{f}$ nên $f$ tăng 2 lần thì $\\lambda$ giảm 2 lần.' },
    { id: 'p1q9', type: 'mc', level: 'H', text: 'Sóng truyền từ nguồn O theo phương Ox. Phần tử môi trường tại M cách O một đoạn $\\dfrac{\\lambda}{4}$ dao động trễ pha so với phần tử tại O một góc',
      options: ['$\\dfrac{\\pi}{4}$', '$\\dfrac{\\pi}{2}$', '$\\pi$', '$2\\pi$'],
      key: 1, explain: 'Sóng truyền đến M sau thời gian $\\dfrac{T}{4}$, nên M trễ pha $\\dfrac{2\\pi}{T}\\cdot\\dfrac{T}{4} = \\dfrac{\\pi}{2}$ so với O.' },
    { id: 'p1q10', type: 'mc', level: 'H', text: 'Một sóng cơ có tần số 50 Hz truyền với tốc độ 2 m/s. Bước sóng của sóng này là',
      options: ['4 cm.', '25 cm.', '100 cm.', '2,5 cm.'],
      key: 0, explain: '$\\lambda = \\dfrac{v}{f} = \\dfrac{2}{50} = 0{,}04$ m = 4 cm.' },

    { id: 'p1q11', type: 'tf', level: 'B', text: 'Xét các đại lượng đặc trưng của sóng cơ.',
      statements: ['Chu kì của sóng bằng chu kì dao động của phần tử sóng.', 'Tần số sóng là đại lượng $f = \\dfrac{1}{T}$.', 'Tốc độ truyền sóng là tốc độ dao động của các phần tử môi trường.', 'Cường độ sóng là năng lượng sóng truyền qua một đơn vị diện tích vuông góc với phương truyền sóng trong một đơn vị thời gian.'],
      key: [true, true, false, true], explain: 'c) Sai: tốc độ truyền sóng là tốc độ lan truyền của biến dạng (dao động) trong môi trường, khác tốc độ dao động của phần tử.' },
    { id: 'p1q12', type: 'tf', level: 'H', text: 'Một sóng hình sin truyền dọc theo một sợi dây dài với tần số 5 Hz và tốc độ truyền sóng 2 m/s.',
      statements: ['Chu kì của sóng là 0,2 s.', 'Bước sóng là 0,4 m.', 'Trong 1 s, sóng truyền được quãng đường 10 m.', 'Các phần tử dây chuyển động ra xa nguồn cùng với sóng với tốc độ 2 m/s.'],
      key: [true, true, false, false], explain: 'a) $T = \\dfrac{1}{f} = 0{,}2$ s. b) $\\lambda = \\dfrac{v}{f} = 0{,}4$ m. c) Sai: $s = vt = 2$ m. d) Sai: phần tử chỉ dao động quanh vị trí cân bằng, không truyền đi theo sóng.' },

    { id: 'p1q13', type: 'sa', level: 'B', text: 'Một sóng cơ có chu kì 0,5 s. Tần số của sóng là bao nhiêu héc (Hz)?',
      key: '2', explain: '$f = \\dfrac{1}{T} = \\dfrac{1}{0{,}5} = 2$ Hz.' },
    { id: 'p1q14', type: 'sa', level: 'B', text: 'Một sóng có bước sóng 0,8 m và tần số 5 Hz. Tốc độ truyền sóng là bao nhiêu mét trên giây (m/s)?',
      key: '4', explain: '$v = \\lambda f = 0{,}8 \\cdot 5 = 4$ m/s.' },
    { id: 'p1q15', type: 'sa', level: 'B', text: 'Sóng âm truyền trong không khí với tốc độ 340 m/s và có tần số 680 Hz. Bước sóng của sóng âm này là bao nhiêu mét (m)?',
      key: '0.5', explain: '$\\lambda = \\dfrac{v}{f} = \\dfrac{340}{680} = 0{,}5$ m.' },
    { id: 'p1q16', type: 'sa', level: 'H', text: 'Một người quan sát một chiếc phao trên mặt hồ thấy nó nhô lên cao 10 lần trong 18 s; khoảng cách giữa hai đỉnh sóng liên tiếp là 2 m. Tốc độ truyền sóng trên mặt hồ là bao nhiêu mét trên giây (m/s)?',
      key: '1', explain: '10 lần nhô lên ứng với 9 chu kì: $T = \\dfrac{18}{9} = 2$ s; $\\lambda = 2$ m; $v = \\dfrac{\\lambda}{T} = 1$ m/s.' },
    { id: 'p1q17', type: 'sa', level: 'H', text: 'Trong thời gian 3 s, sóng truyền một năng lượng 0,6 J qua một diện tích 2 m² vuông góc với phương truyền sóng. Cường độ sóng là bao nhiêu oát trên mét vuông (W/m²)?',
      key: '0.1', explain: '$I = \\dfrac{E}{S\\,\\Delta t} = \\dfrac{0{,}6}{2 \\cdot 3} = 0{,}1$ W/m².' },
    { id: 'p1q18', type: 'sa', level: 'H', text: 'Trên mặt nước, khoảng cách giữa 6 gợn lồi liên tiếp là 1,5 m. Biết tần số sóng là 2 Hz. Tốc độ truyền sóng là bao nhiêu mét trên giây (m/s)?',
      key: '0.6', explain: '6 gợn lồi liên tiếp cách nhau $5\\lambda = 1{,}5$ m nên $\\lambda = 0{,}3$ m; $v = \\lambda f = 0{,}6$ m/s.' }
  ]
};

/* ----- Phiếu 10–18 (Chương II): viết gọn bằng hàm tạo câu ----- */
(function () {
  function mk(pid, list) {
    BANK[pid] = list.map(function (q, i) { q.id = 'p' + pid + 'q' + (i + 1); return q; });
  }
  function mc(level, text, options, key, explain) { return { type: 'mc', level: level, text: text, options: options, key: 'ABCD'.indexOf(key), explain: explain }; }
  function tf(level, text, statements, key, explain) { return { type: 'tf', level: level, text: text, statements: statements, key: key.split('').map(function (c) { return c === 'D'; }), explain: explain }; }
  function sa(level, text, key, explain) { return { type: 'sa', level: level, text: text, key: key, explain: explain }; }

  /* PHIẾU 10 – Bài 9 */
  mk(10, [
    mc('B', 'Sóng ngang là sóng trong đó các phần tử của môi trường dao động theo phương', ['trùng với phương truyền sóng.', 'vuông góc với phương truyền sóng.', 'luôn nằm ngang.', 'luôn thẳng đứng.'], 'B', 'Sóng ngang: phần tử môi trường dao động theo phương vuông góc với phương truyền sóng.'),
    mc('B', 'Sóng dọc là sóng trong đó các phần tử của môi trường dao động theo phương', ['vuông góc với phương truyền sóng.', 'luôn thẳng đứng.', 'trùng với phương truyền sóng.', 'hợp với phương truyền sóng một góc 45°.'], 'C', 'Sóng dọc: phần tử môi trường dao động theo phương trùng với phương truyền sóng.'),
    mc('B', 'Khi sóng cơ truyền qua một môi trường, các phần tử của môi trường', ['chuyển động theo sóng ra xa nguồn.', 'chỉ dao động tại chỗ quanh vị trí cân bằng.', 'đứng yên.', 'chuyển động thẳng đều theo phương truyền sóng.'], 'B', 'Các phần tử chỉ dao động quanh vị trí cân bằng, không chuyển động theo sóng.'),
    mc('B', 'Sóng âm truyền trong không khí là', ['sóng ngang.', 'sóng điện từ.', 'sóng dọc.', 'sóng dừng.'], 'C', 'Sóng âm trong không khí là các lớp không khí nén, dãn lan truyền: sóng dọc.'),
    mc('B', 'Tai người nghe được âm có tần số nằm trong khoảng', ['từ 0 Hz đến 20 Hz.', 'từ 20 Hz đến 20 000 Hz.', 'trên 20 000 Hz.', 'từ 20 Hz đến 2 000 Hz.'], 'B', 'Âm nghe được có tần số từ 20 Hz đến 20 000 Hz.'),
    mc('B', 'Âm nghe càng to khi', ['tần số sóng âm càng lớn.', 'bước sóng của sóng âm càng lớn.', 'biên độ sóng âm càng lớn.', 'tốc độ truyền âm càng nhỏ.'], 'C', 'Biên độ sóng âm càng lớn thì biên độ dao động của màng nhĩ càng lớn, âm nghe càng to.'),
    mc('B', 'Điểm khác biệt căn bản giữa chuyển động của sóng và chuyển động của hạt là sóng', ['truyền năng lượng mà không mang các phần tử vật chất đi cùng.', 'mang các phần tử vật chất đi theo.', 'chỉ truyền được trong chân không.', 'không mang năng lượng.'], 'A', 'Mọi sóng mang năng lượng đi xa mà không mang các phần tử vật chất đi cùng.'),
    mc('H', 'Hai âm có cùng biên độ, âm thứ nhất có tần số lớn hơn âm thứ hai. So với âm thứ hai, âm thứ nhất nghe', ['to hơn.', 'nhỏ hơn.', 'cao hơn.', 'trầm hơn.'], 'C', 'Tần số càng lớn thì âm nghe càng cao; biên độ như nhau nên độ to như nhau.'),
    mc('H', 'Đối với sóng dọc truyền trên một lò xo dài, năng lượng sóng được truyền đi nhờ', ['sự nén, dãn liên tiếp của các vòng lò xo.', 'các vòng lò xo chuyển động ra xa nguồn.', 'trọng lực tác dụng lên lò xo.', 'lực ma sát giữa lò xo và mặt bàn.'], 'A', 'Năng lượng truyền đi bằng sự nén, dãn liên tiếp của các vòng lò xo.'),
    mc('H', 'Trường hợp nào sau đây tạo ra sóng ngang?', ['Sóng âm truyền trong không khí.', 'Đầu một sợi dây dài dao động theo phương vuông góc với dây.', 'Bàn tay đẩy, kéo một đầu lò xo dọc theo trục lò xo.', 'Sóng âm truyền trong nước.'], 'B', 'Phần tử dây dao động vuông góc với phương truyền (dọc dây) nên là sóng ngang.'),
    tf('B', 'Xét sóng ngang, sóng dọc và sự truyền năng lượng của sóng cơ.', ['Sóng âm truyền trong không khí là sóng dọc.', 'Sóng ngang là sóng trong đó các phần tử môi trường dao động theo phương trùng với phương truyền sóng.', 'Sóng mang năng lượng của nguồn đến mọi nơi trên phương truyền sóng.', 'Sóng âm truyền được trong chân không.'], 'DSDS', 'b) Sai: đó là sóng dọc. d) Sai: sóng cơ (sóng âm) không truyền được trong chân không.'),
    tf('H', 'Màng loa dao động với tần số 500 Hz phát âm truyền trong không khí với tốc độ 340 m/s.', ['Các lớp không khí bị nén, dãn xen kẽ lan truyền ra xa loa tạo thành sóng âm.', 'Bước sóng của âm là 0,68 m.', 'Nếu tăng biên độ dao động của màng loa (tần số không đổi) thì âm nghe cao hơn.', 'Các phần tử không khí di chuyển từ loa đến tai người nghe với tốc độ 340 m/s.'], 'DDSS', 'b) $\\lambda = \\dfrac{v}{f} = \\dfrac{340}{500} = 0{,}68$ m. c) Sai: âm to hơn, độ cao không đổi. d) Sai: phần tử chỉ dao động tại chỗ.'),
    sa('B', 'Một âm có tần số 500 Hz. Chu kì của âm này là bao nhiêu mili giây (ms)?', '2', '$T = \\dfrac{1}{f} = \\dfrac{1}{500} = 0{,}002$ s = 2 ms.'),
    sa('B', 'Âm có tần số 330 Hz truyền trong không khí với tốc độ 330 m/s. Bước sóng của âm là bao nhiêu mét (m)?', '1', '$\\lambda = \\dfrac{v}{f} = 1$ m.'),
    sa('B', 'Một sóng ngang truyền trên sợi dây, khoảng cách giữa hai đỉnh sóng liên tiếp là 0,4 m. Bước sóng là bao nhiêu xentimét (cm)?', '40', 'Khoảng cách giữa hai đỉnh sóng liên tiếp bằng một bước sóng: 0,4 m = 40 cm.'),
    sa('H', 'Một học sinh nghe được âm có tần số từ 30 Hz đến 16 000 Hz. Tốc độ truyền âm trong không khí là 330 m/s. Bước sóng ngắn nhất của âm mà học sinh này nghe được là bao nhiêu xentimét (cm)? (Làm tròn đến hàng phần trăm.)', '2.06', '$\\lambda_{min} = \\dfrac{v}{f_{max}} = \\dfrac{330}{16\\,000} \\approx 0{,}0206$ m ≈ 2,06 cm.'),
    sa('H', 'Tốc độ truyền âm trong không khí là 340 m/s. Bước sóng dài nhất của âm mà tai người nghe được (tần số nhỏ nhất 20 Hz) là bao nhiêu mét (m)?', '17', '$\\lambda_{max} = \\dfrac{v}{f_{min}} = \\dfrac{340}{20} = 17$ m.'),
    sa('H', 'Sóng dọc truyền trên một lò xo dài; khoảng cách giữa hai vùng nén liên tiếp là 20 cm, tần số dao động của bàn tay là 5 Hz. Tốc độ truyền sóng là bao nhiêu mét trên giây (m/s)?', '1', 'Hai vùng nén liên tiếp cách nhau $\\lambda = 0{,}2$ m; $v = \\lambda f = 1$ m/s.')
  ]);

  /* PHIẾU 11 – Bài 10 */
  mk(11, [
    mc('B', 'Dao động kí điện tử là thiết bị dùng để', ['phát ra sóng âm có tần số xác định.', 'hiển thị trên màn hình dạng của tín hiệu điện đưa vào cần quan sát.', 'khuếch đại âm thanh.', 'đo tốc độ truyền âm trực tiếp.'], 'B', 'Dao động kí điện tử hiển thị dạng tín hiệu đưa vào cần quan sát.'),
    mc('B', 'Trong thí nghiệm đo tần số của sóng âm, bộ phận biến dao động âm thành tín hiệu điện là', ['âm thoa.', 'búa cao su.', 'micro.', 'giá đỡ âm thoa.'], 'C', 'Micro thu âm và biến dao động âm thành dao động điện.'),
    mc('B', 'Trên dao động kí điện tử, núm SEC/DIV dùng để điều chỉnh', ['giá trị thời gian tương ứng với một ô trên màn hình.', 'độ cao của tín hiệu trên màn hình.', 'độ sáng của màn hình.', 'tần số của âm thoa.'], 'A', 'SEC/DIV điều chỉnh giá trị thời gian ứng với một ô theo phương ngang.'),
    mc('B', 'Trên dao động kí điện tử, núm VOLTS/DIV dùng để điều chỉnh', ['giá trị thời gian ứng với một ô.', 'độ cao của tín hiệu trên màn hình.', 'chế độ TRIGGER.', 'tần số tín hiệu.'], 'B', 'VOLTS/DIV điều chỉnh độ cao của tín hiệu.'),
    mc('B', 'Trong thí nghiệm, âm thoa được làm phát âm bằng cách', ['nối âm thoa với nguồn điện.', 'gõ vào âm thoa bằng búa cao su.', 'đặt âm thoa gần micro.', 'nhúng âm thoa vào nước.'], 'B', 'Dùng búa cao su gõ âm thoa.'),
    mc('B', 'Từ đồ thị tín hiệu trên màn hình dao động kí, đại lượng được đọc ra để tính tần số của âm là', ['biên độ.', 'chu kì.', 'tốc độ truyền âm.', 'bước sóng.'], 'B', 'Đọc chu kì $T$ trên màn hình rồi tính $f = \\dfrac{1}{T}$.'),
    mc('B', 'Gọi $T$ là chu kì đo được. Tần số của sóng âm là', ['$f = T$', '$f = \\dfrac{1}{T}$', '$f = 2\\pi T$', '$f = \\dfrac{T}{2\\pi}$'], 'B', '$f = \\dfrac{1}{T}$.'),
    mc('H', 'Tần số của tín hiệu điện hiển thị trên dao động kí bằng tần số dao động của âm thoa vì', ['micro biến dao động âm thành dao động điện có cùng tần số.', 'dao động kí tự tạo ra tín hiệu cùng tần số.', 'bộ khuếch đại làm thay đổi tần số.', 'âm thoa được nối trực tiếp với dao động kí.'], 'A', 'Màng micro dao động cùng tần số với sóng âm nên tín hiệu điện có cùng tần số.'),
    mc('H', 'Trên màn hình dao động kí, một chu kì của tín hiệu chiếm 4 ô theo phương ngang, mỗi ô ứng với 0,5 ms. Tần số của âm là', ['250 Hz.', '500 Hz.', '125 Hz.', '2 000 Hz.'], 'B', '$T = 4 \\cdot 0{,}5 = 2$ ms; $f = \\dfrac{1}{T} = 500$ Hz.'),
    mc('H', 'Để giảm ảnh hưởng của tiếng ồn bên ngoài đến phép đo, cách làm hợp lí là', ['đặt micro thật xa âm thoa.', 'đặt micro gần âm thoa và làm thí nghiệm ở nơi yên tĩnh.', 'tăng VOLTS/DIV lên giá trị lớn nhất.', 'gõ âm thoa thật nhẹ.'], 'B', 'Micro gần nguồn âm (khoảng 20 cm) và môi trường yên tĩnh giúp tín hiệu rõ, ít nhiễu.'),
    tf('B', 'Xét dao động kí điện tử dùng trong thí nghiệm đo tần số sóng âm.', ['Dao động kí đo được tần số, chu kì, khoảng thời gian của tín hiệu điện.', 'Mỗi dao động kí chỉ đo được tín hiệu có hiệu điện thế nhất định; vượt quá có thể làm hỏng thiết bị.', 'Khi đo, chọn chế độ TRIGGER là Auto.', 'Dao động kí đo trực tiếp được tốc độ truyền âm.'], 'DDDS', 'd) Sai: dao động kí hiển thị tín hiệu, không đo trực tiếp tốc độ truyền âm.'),
    tf('H', 'Đo chu kì âm do một âm thoa phát ra ba lần được: 2,28 ms; 2,26 ms; 2,30 ms.', ['Giá trị trung bình của chu kì là 2,28 ms.', 'Tần số âm xấp xỉ 439 Hz.', 'Sai số tuyệt đối trung bình của phép đo chu kì là 0,05 ms.', 'Nếu gõ âm thoa mạnh hơn thì chu kì đo được giảm.'], 'DDSS', 'a) $\\bar T = 2{,}28$ ms. b) $f = \\dfrac{1}{2{,}28\\cdot 10^{-3}} \\approx 439$ Hz. c) Sai: $\\overline{\\Delta T} = \\dfrac{0 + 0{,}02 + 0{,}02}{3} \\approx 0{,}01$ ms. d) Sai: gõ mạnh làm biên độ tăng, chu kì không đổi.'),
    sa('B', 'Chu kì của một tín hiệu âm đo được là 2 ms. Tần số của âm là bao nhiêu héc (Hz)?', '500', '$f = \\dfrac{1}{T} = \\dfrac{1}{0{,}002} = 500$ Hz.'),
    sa('B', 'Một chu kì tín hiệu chiếm 5 ô trên màn hình, mỗi ô ứng với 0,5 ms. Chu kì của tín hiệu là bao nhiêu mili giây (ms)?', '2.5', '$T = 5 \\cdot 0{,}5 = 2{,}5$ ms.'),
    sa('B', 'Âm thoa ghi tần số 440 Hz. Chu kì dao động của âm thoa là bao nhiêu mili giây (ms)? (Làm tròn đến hàng phần trăm.)', '2.27', '$T = \\dfrac{1}{440} \\approx 0{,}00227$ s ≈ 2,27 ms.'),
    sa('H', 'Trên màn hình dao động kí có 4 chu kì tín hiệu chiếm trọn 10 ô, mỗi ô ứng với 1 ms. Tần số của âm là bao nhiêu héc (Hz)?', '400', '$4T = 10$ ms nên $T = 2{,}5$ ms; $f = \\dfrac{1}{T} = 400$ Hz.'),
    sa('H', 'Tần số âm thoa đo được là 436 Hz, giá trị ghi trên âm thoa là 440 Hz. Độ chênh lệch tỉ đối giữa hai giá trị là bao nhiêu phần trăm (%)? (Làm tròn đến hàng phần mười.)', '0.9', '$\\dfrac{|440 - 436|}{440}\\cdot 100\\% \\approx 0{,}9\\%$.'),
    sa('H', 'Trên màn hình, khoảng cách giữa hai đỉnh liên tiếp của tín hiệu là 4 ô, mỗi ô ứng với 0,25 ms. Tần số của âm là bao nhiêu héc (Hz)?', '1000', '$T = 4\\cdot 0{,}25 = 1$ ms; $f = 1\\,000$ Hz.')
  ]);

  /* PHIẾU 12 – Bài 11 */
  mk(12, [
    mc('B', 'Sóng điện từ là', ['sóng cơ lan truyền trong môi trường đàn hồi.', 'điện từ trường lan truyền trong không gian.', 'dòng điện chạy trong dây dẫn.', 'sóng dọc truyền trong không khí.'], 'B', 'Sóng điện từ là điện từ trường lan truyền trong không gian.'),
    mc('B', 'Trong chân không, sóng điện từ truyền với tốc độ', ['$3\\cdot 10^{8}$ m/s.', '340 m/s.', '$3\\cdot 10^{5}$ m/s.', '1 500 m/s.'], 'A', 'Sóng điện từ truyền trong chân không với tốc độ $c = 3\\cdot 10^{8}$ m/s.'),
    mc('B', 'Phát biểu nào sau đây về sóng điện từ là đúng?', ['Sóng điện từ là sóng dọc.', 'Sóng điện từ không truyền được trong chân không.', 'Sóng điện từ là sóng ngang.', 'Sóng điện từ chỉ truyền được trong chất rắn.'], 'C', 'Sóng điện từ là sóng ngang và truyền được trong chân không.'),
    mc('B', 'Trong chân không, ánh sáng nhìn thấy có bước sóng nằm trong khoảng', ['từ 0,38 μm đến 0,76 μm.', 'từ 0,76 μm đến 1 mm.', 'từ 1 nm đến 380 nm.', 'từ 1 mm đến 100 km.'], 'A', 'Ánh sáng nhìn thấy: 0,38 μm đến 0,76 μm.'),
    mc('B', 'Bức xạ có tác dụng nhiệt nổi bật là', ['tia tử ngoại.', 'tia X.', 'tia hồng ngoại.', 'tia gamma.'], 'C', 'Đặc trưng nổi bật của tia hồng ngoại là tác dụng nhiệt.'),
    mc('B', 'Sóng điện từ được dùng trong phát thanh, truyền hình và điện thoại di động là', ['tia X.', 'sóng vô tuyến.', 'tia gamma.', 'tia tử ngoại.'], 'B', 'Sóng vô tuyến dùng để truyền thông tin: phát thanh, truyền hình, điện thoại di động.'),
    mc('B', 'Bức xạ có bước sóng ngắn nhất trong thang sóng điện từ là', ['tia X.', 'tia tử ngoại.', 'tia gamma.', 'sóng vô tuyến.'], 'C', 'Tia gamma có bước sóng ngắn nhất (khoảng $10^{-5}$ nm đến 0,1 nm).'),
    mc('H', 'Các bức xạ được sắp xếp theo thứ tự bước sóng tăng dần là', ['tia X, tia tử ngoại, ánh sáng nhìn thấy, tia hồng ngoại.', 'tia hồng ngoại, ánh sáng nhìn thấy, tia tử ngoại, tia X.', 'tia tử ngoại, tia X, tia hồng ngoại, ánh sáng nhìn thấy.', 'ánh sáng nhìn thấy, tia X, tia hồng ngoại, tia tử ngoại.'], 'A', 'Theo thang sóng điện từ: tia X < tử ngoại < nhìn thấy < hồng ngoại.'),
    mc('H', 'Bức xạ có bước sóng 5 μm trong chân không thuộc loại', ['ánh sáng nhìn thấy.', 'tia tử ngoại.', 'tia hồng ngoại.', 'tia X.'], 'C', '5 μm nằm trong khoảng 0,76 μm đến 1 mm nên là tia hồng ngoại.'),
    mc('H', 'Thợ hàn điện phải đeo mặt nạ che mặt khi hàn vì hồ quang điện phát ra mạnh', ['tia hồng ngoại.', 'tia tử ngoại.', 'sóng vô tuyến.', 'tia gamma.'], 'B', 'Hồ quang điện là nguồn phát tia tử ngoại mạnh, có hại cho da và mắt.'),
    tf('B', 'Xét các tính chất của sóng điện từ.', ['Sóng điện từ truyền được trong chân không.', 'Tia X có bước sóng dài hơn tia tử ngoại.', 'Tia tử ngoại được dùng để diệt khuẩn, tiệt trùng.', 'Vật có nhiệt độ cao hơn môi trường xung quanh thì phát ra tia hồng ngoại.'], 'DSDD', 'b) Sai: tia X (30 pm đến 3 nm) có bước sóng ngắn hơn tia tử ngoại.'),
    tf('H', 'Một đài phát sóng có tần số 100 MHz; coi tốc độ truyền sóng trong không khí bằng $3\\cdot 10^{8}$ m/s.', ['Bước sóng của sóng là 3 m.', 'Sóng này thuộc vùng sóng vô tuyến.', 'Sóng này là sóng dọc.', 'Tần số của sóng này lớn hơn tần số của ánh sáng nhìn thấy.'], 'DDSS', 'a) $\\lambda = \\dfrac{c}{f} = \\dfrac{3\\cdot 10^{8}}{10^{8}} = 3$ m. c) Sai: sóng điện từ là sóng ngang. d) Sai: ánh sáng nhìn thấy có tần số cỡ $10^{14}$ Hz.'),
    sa('B', 'Một sóng điện từ có tần số 1 MHz truyền trong chân không. Bước sóng của nó là bao nhiêu mét (m)?', '300', '$\\lambda = \\dfrac{c}{f} = \\dfrac{3\\cdot 10^{8}}{10^{6}} = 300$ m.'),
    sa('B', 'Một sóng điện từ có bước sóng 0,5 m trong chân không. Tần số của sóng là bao nhiêu mêgahéc (MHz)?', '600', '$f = \\dfrac{c}{\\lambda} = 6\\cdot 10^{8}$ Hz = 600 MHz.'),
    sa('B', 'Khoảng cách từ Mặt Trời đến Trái Đất khoảng $1{,}5\\cdot 10^{11}$ m. Ánh sáng truyền từ Mặt Trời đến Trái Đất mất khoảng bao nhiêu giây (s)?', '500', '$t = \\dfrac{s}{c} = \\dfrac{1{,}5\\cdot 10^{11}}{3\\cdot 10^{8}} = 500$ s.'),
    sa('H', 'Một vệ tinh địa tĩnh ở độ cao 36 000 km, ngay phía trên một đài phát. Thời gian sóng truyền thẳng từ đài lên vệ tinh là bao nhiêu giây (s)?', '0.12', '$t = \\dfrac{3{,}6\\cdot 10^{7}}{3\\cdot 10^{8}} = 0{,}12$ s.'),
    sa('H', 'Ánh sáng đỏ có bước sóng 0,75 μm trong chân không. Tần số của nó là $x\\cdot 10^{14}$ Hz. Tìm $x$.', '4', '$f = \\dfrac{c}{\\lambda} = \\dfrac{3\\cdot 10^{8}}{0{,}75\\cdot 10^{-6}} = 4\\cdot 10^{14}$ Hz.'),
    sa('H', 'Một radar phát sóng điện từ tới máy bay; tín hiệu phản xạ trở về radar sau $2\\cdot 10^{-4}$ s. Khoảng cách từ radar đến máy bay là bao nhiêu kilômét (km)?', '30', 'Sóng đi và về: $d = \\dfrac{ct}{2} = \\dfrac{3\\cdot 10^{8}\\cdot 2\\cdot 10^{-4}}{2} = 3\\cdot 10^{4}$ m = 30 km.')
  ]);

  /* PHIẾU 13 – Bài 12 */
  mk(13, [
    mc('B', 'Hai nguồn kết hợp là hai nguồn dao động', ['cùng biên độ, khác tần số.', 'cùng phương, cùng tần số và có độ lệch pha không đổi theo thời gian.', 'cùng tần số, độ lệch pha thay đổi theo thời gian.', 'khác phương, cùng biên độ.'], 'B', 'Nguồn kết hợp: cùng phương, cùng tần số, độ lệch pha không đổi theo thời gian.'),
    mc('B', 'Trong vùng giao thoa của hai sóng kết hợp, tại những điểm hai sóng luôn dao động cùng pha thì phần tử môi trường dao động với biên độ', ['cực đại.', 'cực tiểu.', 'bằng không.', 'bằng biên độ một sóng.'], 'A', 'Hai sóng cùng pha tăng cường nhau: biên độ cực đại.'),
    mc('B', 'Hai nguồn kết hợp dao động cùng pha, bước sóng $\\lambda$. Điểm M có hiệu đường đi $d_2 - d_1$ dao động với biên độ cực đại khi ($k = 0, \\pm 1, \\pm 2, \\ldots$)', ['$d_2 - d_1 = k\\lambda$', '$d_2 - d_1 = \\left(k + \\dfrac{1}{2}\\right)\\lambda$', '$d_2 - d_1 = k\\dfrac{\\lambda}{4}$', '$d_2 + d_1 = k\\lambda$'], 'A', 'Cực đại: $d_2 - d_1 = k\\lambda$.'),
    mc('B', 'Với hai nguồn kết hợp cùng pha, điểm dao động với biên độ cực tiểu khi ($k = 0, \\pm 1, \\pm 2, \\ldots$)', ['$d_2 - d_1 = k\\lambda$', '$d_2 - d_1 = \\left(k + \\dfrac{1}{2}\\right)\\lambda$', '$d_2 - d_1 = 2k\\lambda$', '$d_2 + d_1 = \\left(k + \\dfrac{1}{2}\\right)\\lambda$'], 'B', 'Cực tiểu: $d_2 - d_1 = \\left(k + \\dfrac{1}{2}\\right)\\lambda$.'),
    mc('B', 'Trong thí nghiệm Young, gọi $a$ là khoảng cách giữa hai khe, $D$ là khoảng cách từ hai khe đến màn, $\\lambda$ là bước sóng. Khoảng vân là', ['$i = \\dfrac{\\lambda a}{D}$', '$i = \\dfrac{\\lambda D}{a}$', '$i = \\dfrac{aD}{\\lambda}$', '$i = \\dfrac{a}{\\lambda D}$'], 'B', '$i = \\dfrac{\\lambda D}{a}$.'),
    mc('B', 'Trong thí nghiệm Young, khoảng vân là khoảng cách giữa', ['vân sáng và vân tối liền kề.', 'hai vân sáng (hoặc hai vân tối) liên tiếp.', 'hai khe hẹp.', 'hai khe và màn quan sát.'], 'B', 'Khoảng vân $i$ là khoảng cách giữa hai vân sáng hoặc hai vân tối liên tiếp.'),
    mc('B', 'Hiện tượng giao thoa là hiện tượng đặc trưng của', ['chuyển động thẳng đều.', 'quá trình sóng.', 'chuyển động của hạt.', 'dao động tắt dần.'], 'B', 'Giao thoa là hiện tượng đặc trưng của sóng.'),
    mc('H', 'Trên mặt nước có hai nguồn kết hợp cùng pha tạo sóng có bước sóng $\\lambda$. Trên đoạn thẳng nối hai nguồn, khoảng cách giữa hai cực đại giao thoa liên tiếp là', ['$\\lambda$', '$\\dfrac{\\lambda}{2}$', '$\\dfrac{\\lambda}{4}$', '$2\\lambda$'], 'B', 'Trên đoạn nối hai nguồn, hai cực đại liên tiếp cách nhau $\\dfrac{\\lambda}{2}$.'),
    mc('H', 'Trong thí nghiệm Young, nếu dùng ánh sáng trắng thì vân sáng chính giữa có màu', ['đỏ.', 'tím.', 'trắng.', 'lục.'], 'C', 'Tại vân trung tâm mọi ánh sáng đơn sắc đều cho vân sáng nên chồng chập thành màu trắng.'),
    mc('H', 'Trong thí nghiệm Young, giữ nguyên $a$ và $\\lambda$, tăng khoảng cách từ hai khe đến màn lên 2 lần thì khoảng vân', ['giảm 2 lần.', 'tăng 2 lần.', 'không đổi.', 'tăng 4 lần.'], 'B', '$i = \\dfrac{\\lambda D}{a}$ tỉ lệ thuận với $D$.'),
    tf('B', 'Xét hiện tượng giao thoa sóng.', ['Hai sóng do hai nguồn kết hợp phát ra gọi là hai sóng kết hợp.', 'Hiện tượng giao thoa ánh sáng chứng tỏ ánh sáng có tính chất sóng.', 'Trong thí nghiệm Young, vị trí vân sáng là $x_s = k\\dfrac{\\lambda D}{a}$.', 'Tại những điểm hai sóng kết hợp luôn ngược pha, phần tử môi trường dao động với biên độ cực đại.'], 'DDDS', 'd) Sai: hai sóng ngược pha triệt tiêu nhau, biên độ cực tiểu.'),
    tf('H', 'Thí nghiệm Young với $a = 0{,}2$ mm, $D = 1{,}2$ m; khoảng vân đo được $i = 3{,}6$ mm.', ['Bước sóng ánh sáng là 0,6 μm.', 'Vân sáng bậc 2 cách vân trung tâm 7,2 mm.', 'Vân tối thứ nhất cách vân trung tâm 3,6 mm.', 'Tần số của ánh sáng là $5\\cdot 10^{14}$ Hz.'], 'DDSD', 'a) $\\lambda = \\dfrac{ia}{D} = \\dfrac{3{,}6\\cdot 10^{-3}\\cdot 0{,}2\\cdot 10^{-3}}{1{,}2} = 0{,}6$ μm. b) $2i = 7{,}2$ mm. c) Sai: $\\dfrac{i}{2} = 1{,}8$ mm. d) $f = \\dfrac{c}{\\lambda} = 5\\cdot 10^{14}$ Hz.'),
    sa('B', 'Sóng trên mặt nước có tốc độ 20 cm/s và tần số 40 Hz. Bước sóng là bao nhiêu xentimét (cm)?', '0.5', '$\\lambda = \\dfrac{v}{f} = \\dfrac{20}{40} = 0{,}5$ cm.'),
    sa('B', 'Thí nghiệm Young với $\\lambda = 0{,}5$ μm, $a = 1$ mm, $D = 2$ m. Khoảng vân là bao nhiêu milimét (mm)?', '1', '$i = \\dfrac{\\lambda D}{a} = \\dfrac{0{,}5\\cdot 10^{-6}\\cdot 2}{10^{-3}} = 10^{-3}$ m = 1 mm.'),
    sa('B', 'Trong thí nghiệm Young, khoảng vân là 1,2 mm. Vân sáng bậc 3 cách vân sáng trung tâm bao nhiêu milimét (mm)?', '3.6', '$x_3 = 3i = 3{,}6$ mm.'),
    sa('H', 'Trong thí nghiệm giao thoa sóng nước, tốc độ truyền sóng là 20 cm/s, cần rung có tần số 40 Hz. Khoảng cách giữa hai điểm cực đại giao thoa cạnh nhau trên đoạn $S_1S_2$ là bao nhiêu xentimét (cm)?', '0.25', '$\\lambda = 0{,}5$ cm; hai cực đại liên tiếp cách nhau $\\dfrac{\\lambda}{2} = 0{,}25$ cm.'),
    sa('H', 'Thí nghiệm Young với $a = 0{,}15$ mm, $D = 1{,}20$ m; khoảng cách giữa 12 vân sáng liên tiếp là 52 mm. Bước sóng ánh sáng là bao nhiêu micrômét (μm)? (Làm tròn đến hàng phần trăm.)', '0.59', '12 vân sáng liên tiếp có 11 khoảng vân: $i = \\dfrac{52}{11} \\approx 4{,}73$ mm; $\\lambda = \\dfrac{ia}{D} \\approx 0{,}59$ μm.'),
    sa('H', 'Hai nguồn kết hợp cùng pha trên mặt nước tạo sóng có bước sóng 2 cm. Điểm M cách hai nguồn lần lượt 10 cm và 16 cm nằm trên vân cực đại bậc $k$ bằng bao nhiêu?', '3', '$d_2 - d_1 = 6$ cm $= 3\\lambda$ nên M thuộc cực đại bậc 3.')
  ]);

  /* PHIẾU 14 – Bài 13 */
  mk(14, [
    mc('B', 'Sóng dừng là', ['sóng không truyền năng lượng trong môi trường.', 'sóng tổng hợp tạo bởi hai sóng cùng biên độ, cùng bước sóng truyền theo hai hướng ngược nhau giao thoa với nhau.', 'sóng chỉ truyền trong chân không.', 'sóng có tốc độ truyền bằng không.'], 'B', 'Định nghĩa sóng dừng theo SGK.'),
    mc('B', 'Trong sóng dừng, nút sóng là những điểm', ['dao động với biên độ cực đại.', 'luôn đứng yên.', 'dao động cùng pha với nguồn.', 'có tốc độ lớn nhất.'], 'B', 'Nút sóng là những điểm luôn đứng yên.'),
    mc('B', 'Trong sóng dừng, khoảng cách giữa hai nút sóng liên tiếp bằng', ['$\\lambda$', '$\\dfrac{\\lambda}{2}$', '$\\dfrac{\\lambda}{4}$', '$2\\lambda$'], 'B', 'Hai nút liên tiếp cách nhau $\\dfrac{\\lambda}{2}$.'),
    mc('B', 'Trong sóng dừng, khoảng cách giữa một nút sóng và bụng sóng liền kề bằng', ['$\\lambda$', '$\\dfrac{\\lambda}{2}$', '$\\dfrac{\\lambda}{4}$', '$\\dfrac{3\\lambda}{4}$'], 'C', 'Nút và bụng liền kề cách nhau $\\dfrac{\\lambda}{4}$.'),
    mc('B', 'Điều kiện để có sóng dừng trên sợi dây dài $L$ có hai đầu cố định là ($n = 1, 2, 3, \\ldots$)', ['$L = n\\lambda$', '$L = n\\dfrac{\\lambda}{2}$', '$L = (2n + 1)\\dfrac{\\lambda}{4}$', '$L = n\\dfrac{\\lambda}{4}$'], 'B', '$L = n\\dfrac{\\lambda}{2}$.'),
    mc('B', 'Điều kiện để có sóng dừng trên sợi dây dài $L$ có một đầu cố định, một đầu tự do là ($n = 0, 1, 2, \\ldots$)', ['$L = n\\dfrac{\\lambda}{2}$', '$L = (2n + 1)\\dfrac{\\lambda}{4}$', '$L = n\\lambda$', '$L = (2n + 1)\\dfrac{\\lambda}{2}$'], 'B', '$L = (2n + 1)\\dfrac{\\lambda}{4}$.'),
    mc('B', 'Trong thực tế, sóng dừng thường là sự tổng hợp của', ['hai sóng điện từ.', 'sóng tới và sóng phản xạ của nó.', 'hai sóng có tần số khác nhau.', 'sóng ngang và sóng dọc.'], 'B', 'Sóng dừng là tổng hợp của sóng tới và sóng phản xạ.'),
    mc('H', 'Trên một sợi dây có hai đầu cố định đang có sóng dừng với 3 bụng sóng. Số nút sóng trên dây (kể cả hai đầu) là', ['3.', '4.', '5.', '6.'], 'B', 'Với $n$ bụng thì có $n + 1$ nút: 4 nút.'),
    mc('H', 'Khi bấm phím đàn làm chiều dài phần dây dao động ngắn lại (tốc độ truyền sóng trên dây không đổi), tần số âm cơ bản do dây phát ra', ['giảm.', 'tăng.', 'không đổi.', 'giảm rồi tăng.'], 'B', '$f = \\dfrac{v}{2L}$: $L$ giảm thì $f$ tăng.'),
    mc('H', 'Trên một sợi dây có sóng dừng với bước sóng 40 cm. Khoảng cách giữa hai bụng sóng liên tiếp là', ['10 cm.', '20 cm.', '40 cm.', '80 cm.'], 'B', 'Hai bụng liên tiếp cách nhau $\\dfrac{\\lambda}{2} = 20$ cm.'),
    tf('B', 'Xét đặc điểm của sóng dừng.', ['Bụng sóng là những điểm dao động với biên độ cực đại.', 'Hai bụng sóng liên tiếp cách nhau một bước sóng.', 'Trong ống sáo, kèn, cột không khí dao động tạo ra sóng dừng.', 'Điều kiện có sóng dừng trên dây hai đầu cố định là chiều dài dây bằng một số nguyên lần bước sóng.'], 'DSDS', 'b) Sai: cách nhau $\\dfrac{\\lambda}{2}$. d) Sai: bằng số nguyên lần nửa bước sóng.'),
    tf('H', 'Một sợi dây đàn hồi dài 1,2 m có hai đầu cố định, đang có sóng dừng với 4 bụng sóng; tần số sóng là 50 Hz.', ['Trên dây có 5 nút sóng kể cả hai đầu.', 'Bước sóng là 0,6 m.', 'Tốc độ truyền sóng trên dây là 30 m/s.', 'Nếu trên dây chỉ có một bụng sóng (tốc độ truyền sóng không đổi) thì tần số là 25 Hz.'], 'DDDS', 'b) $L = 4\\cdot\\dfrac{\\lambda}{2}$ nên $\\lambda = 0{,}6$ m. c) $v = \\lambda f = 30$ m/s. d) Sai: $f_1 = \\dfrac{v}{2L} = 12{,}5$ Hz.'),
    sa('B', 'Một sợi dây đàn hồi dài 0,6 m có hai đầu cố định, dao động với một bụng sóng. Bước sóng là bao nhiêu mét (m)?', '1.2', '$L = \\dfrac{\\lambda}{2}$ nên $\\lambda = 2L = 1{,}2$ m.'),
    sa('B', 'Sóng dừng trên dây có bước sóng 20 cm. Khoảng cách giữa hai nút sóng liên tiếp là bao nhiêu xentimét (cm)?', '10', '$\\dfrac{\\lambda}{2} = 10$ cm.'),
    sa('B', 'Sợi dây dài 1 m có hai đầu cố định, đang có sóng dừng với 2 bụng sóng. Bước sóng là bao nhiêu mét (m)?', '1', '$L = 2\\cdot\\dfrac{\\lambda}{2} = \\lambda$ nên $\\lambda = 1$ m.'),
    sa('H', 'Sợi dây dài 1,2 m có hai đầu cố định, có sóng dừng với 4 bụng sóng; tần số sóng là 15 Hz. Tốc độ truyền sóng trên dây là bao nhiêu mét trên giây (m/s)?', '9', '$\\lambda = \\dfrac{2L}{4} = 0{,}6$ m; $v = \\lambda f = 9$ m/s.'),
    sa('H', 'Một ống khí có một đầu kín, một đầu hở, dài 0,85 m. Tốc độ truyền âm trong không khí là 340 m/s. Tần số âm cơ bản (ứng với $n = 0$) do ống phát ra là bao nhiêu héc (Hz)?', '100', '$L = \\dfrac{\\lambda}{4}$ nên $\\lambda = 3{,}4$ m; $f = \\dfrac{v}{\\lambda} = 100$ Hz.'),
    sa('H', 'Dây đàn dài 0,65 m có hai đầu cố định; tốc độ truyền sóng trên dây là 286 m/s. Tần số âm cơ bản do dây đàn phát ra là bao nhiêu héc (Hz)?', '220', '$f = \\dfrac{v}{2L} = \\dfrac{286}{1{,}3} = 220$ Hz.')
  ]);

  /* PHIẾU 15 – Bài 14 */
  mk(15, [
    mc('B', 'Gọi $v$ là tốc độ truyền sóng, $T$ là chu kì sóng. Bước sóng được tính bằng', ['$\\lambda = vT$', '$\\lambda = \\dfrac{T}{v}$', '$\\lambda = \\dfrac{v}{T}$', '$\\lambda = v + T$'], 'A', '$\\lambda = vT$.'),
    mc('B', 'Trên đồ thị $(u - x)$ của một sóng hình sin, khoảng cách giữa hai đỉnh sóng liên tiếp bằng', ['biên độ sóng.', 'một bước sóng.', 'nửa bước sóng.', 'một chu kì.'], 'B', 'Hai đỉnh sóng liên tiếp cách nhau một bước sóng.'),
    mc('B', 'Trên đồ thị $(u - x)$ của một sóng hình sin, giá trị lớn nhất của $|u|$ bằng', ['bước sóng.', 'biên độ sóng.', 'tần số sóng.', 'tốc độ truyền sóng.'], 'B', 'Độ dịch chuyển lớn nhất của phần tử sóng là biên độ sóng.'),
    mc('B', 'Hai điểm trên cùng một phương truyền sóng, cách nhau một bước sóng thì dao động', ['cùng pha.', 'ngược pha.', 'vuông pha.', 'lệch pha $\\dfrac{\\pi}{4}$.'], 'A', 'Cách nhau $\\lambda$ thì dao động cùng pha.'),
    mc('B', 'Hai điểm trên cùng một phương truyền sóng, cách nhau nửa bước sóng thì dao động', ['cùng pha.', 'ngược pha.', 'vuông pha.', 'lệch pha $\\dfrac{\\pi}{3}$.'], 'B', 'Cách nhau $\\dfrac{\\lambda}{2}$ thì dao động ngược pha.'),
    mc('B', 'Trong thí nghiệm Young, bước sóng ánh sáng được xác định bằng công thức', ['$\\lambda = \\dfrac{ia}{D}$', '$\\lambda = \\dfrac{iD}{a}$', '$\\lambda = \\dfrac{aD}{i}$', '$\\lambda = iaD$'], 'A', '$\\lambda = \\dfrac{ia}{D}$.'),
    mc('B', 'Một sóng âm truyền được quãng đường 91,4 m trong 0,27 s. Tốc độ truyền âm xấp xỉ bằng', ['24,7 m/s.', '338,5 m/s.', '52,0 m/s.', '0,003 m/s.'], 'B', '$v = \\dfrac{s}{t} = \\dfrac{91{,}4}{0{,}27} \\approx 338{,}5$ m/s.'),
    mc('H', 'Một sóng hình sin có tốc độ truyền 1 m/s và bước sóng 10 cm. Tần số của sóng là', ['0,1 Hz.', '10 Hz.', '100 Hz.', '1 Hz.'], 'B', '$f = \\dfrac{v}{\\lambda} = \\dfrac{1}{0{,}1} = 10$ Hz.'),
    mc('H', 'Thiết bị tạo sóng trên mặt nước dao động với tần số 2 Hz; khoảng cách giữa hai đỉnh sóng liên tiếp là 10 cm. Tốc độ truyền sóng là', ['5 cm/s.', '12 cm/s.', '20 cm/s.', '0,2 cm/s.'], 'C', '$v = \\lambda f = 10 \\cdot 2 = 20$ cm/s.'),
    mc('H', 'Âm truyền trong một môi trường với tốc độ 338,5 m/s. Âm có tần số 442 Hz truyền trong môi trường đó có bước sóng xấp xỉ', ['1,31 m.', '0,77 m.', '1,76 m.', '0,38 m.'], 'B', '$\\lambda = \\dfrac{v}{f} = \\dfrac{338{,}5}{442} \\approx 0{,}77$ m.'),
    tf('B', 'Đồ thị $(u - x)$ của một sóng hình sin cho thấy biên độ sóng là 6 cm và khoảng cách giữa hai đỉnh sóng liên tiếp là 10 cm.', ['Biên độ sóng là 6 cm.', 'Bước sóng là 10 cm.', 'Hai điểm trên phương truyền sóng cách nhau 5 cm dao động cùng pha.', 'Hai điểm trên phương truyền sóng cách nhau 20 cm dao động cùng pha.'], 'DDSD', 'c) Sai: 5 cm $= \\dfrac{\\lambda}{2}$, dao động ngược pha. d) 20 cm $= 2\\lambda$, cùng pha.'),
    tf('H', 'Thí nghiệm Young với $a = 2$ mm, $D = 1{,}2$ m; hai khe được chiếu đồng thời hai bức xạ $\\lambda_1 = 0{,}66$ μm (đỏ) và $\\lambda_2 = 0{,}55$ μm (lục).', ['Khoảng vân của ánh sáng đỏ là 0,396 mm.', 'Khoảng vân của ánh sáng lục là 0,33 mm.', 'Vân sáng trung tâm có màu hỗn hợp của đỏ và lục.', 'Vân sáng gần nhất cùng màu với vân trung tâm cách vân trung tâm 0,99 mm.'], 'DDDS', 'a) $i_1 = \\dfrac{\\lambda_1 D}{a} = 0{,}396$ mm. b) $i_2 = 0{,}33$ mm. d) Sai: $k_1 i_1 = k_2 i_2$ khi $k_1 = 5$, $k_2 = 6$: $x = 1{,}98$ mm.'),
    sa('B', 'Âm có tần số 170 Hz truyền trong không khí với tốc độ 340 m/s. Bước sóng là bao nhiêu mét (m)?', '2', '$\\lambda = \\dfrac{v}{f} = 2$ m.'),
    sa('B', 'Một sóng có bước sóng 1,5 m và chu kì 0,5 s. Tốc độ truyền sóng là bao nhiêu mét trên giây (m/s)?', '3', '$v = \\dfrac{\\lambda}{T} = 3$ m/s.'),
    sa('B', 'Trong thí nghiệm Young, khoảng vân là 0,5 mm. Vân sáng bậc 4 cách vân trung tâm bao nhiêu milimét (mm)?', '2', '$x_4 = 4i = 2$ mm.'),
    sa('H', 'Thí nghiệm Young: $a = 0{,}6$ mm, khoảng vân trên màn là 1 mm. Tịnh tiến màn lại gần mặt phẳng hai khe 25 cm thì khoảng vân là 0,8 mm. Bước sóng ánh sáng là bao nhiêu micrômét (μm)?', '0.48', '$\\dfrac{i}{i\'} = \\dfrac{D}{D - 0{,}25} = 1{,}25$ nên $D = 1{,}25$ m; $\\lambda = \\dfrac{ia}{D} = 0{,}48$ μm.'),
    sa('H', 'Một chiếc thuyền dao động tạo sóng trên mặt hồ, thực hiện 24 dao động trong 40 s; ngọn sóng tới bờ cách thuyền 10 m sau 5 s. Bước sóng là bao nhiêu mét (m)? (Làm tròn đến hàng phần mười.)', '3.3', '$T = \\dfrac{40}{24} = \\dfrac{5}{3}$ s; $v = \\dfrac{10}{5} = 2$ m/s; $\\lambda = vT \\approx 3{,}3$ m.'),
    sa('H', 'Một sóng có tốc độ truyền 4 m/s và tần số 10 Hz. Khoảng cách giữa hai điểm gần nhau nhất trên phương truyền sóng dao động ngược pha là bao nhiêu xentimét (cm)?', '20', '$\\lambda = \\dfrac{v}{f} = 0{,}4$ m; khoảng cách cần tìm $\\dfrac{\\lambda}{2} = 20$ cm.')
  ]);

  /* PHIẾU 16 – Bài 15 */
  mk(16, [
    mc('B', 'Trong thí nghiệm đo tốc độ truyền âm bằng ống trụ, bộ phận dùng để thay đổi chiều dài cột không khí là', ['loa.', 'pit-tông.', 'máy phát tần số.', 'giá đỡ.'], 'B', 'Kéo pit-tông di chuyển trong ống để thay đổi chiều dài cột khí.'),
    mc('B', 'Nguồn âm trong thí nghiệm đo tốc độ truyền âm là', ['loa nối với máy phát tần số (hoặc âm thoa).', 'micro.', 'pit-tông.', 'dao động kí.'], 'A', 'Loa nối với máy phát tần số phát âm; có thể dùng âm thoa thay cho loa.'),
    mc('B', 'Âm trong ống nghe to nhất khi trong cột không khí có', ['sóng dừng.', 'sóng điện từ.', 'sóng ngang.', 'sóng tắt dần.'], 'A', 'Phép đo dựa trên hiện tượng sóng dừng trong cột không khí.'),
    mc('B', 'Khoảng cách giữa hai vị trí liên tiếp của pit-tông mà âm nghe to nhất bằng', ['$\\lambda$', '$\\dfrac{\\lambda}{2}$', '$\\dfrac{\\lambda}{4}$', '$2\\lambda$'], 'B', '$d = l_2 - l_1 = \\dfrac{\\lambda}{2}$.'),
    mc('B', 'Với $d = l_2 - l_1$ và $f$ là tần số âm, tốc độ truyền âm được tính bằng', ['$v = df$', '$v = 2df$', '$v = \\dfrac{d}{f}$', '$v = 4df$'], 'B', '$v = \\lambda f = 2df$.'),
    mc('B', 'Theo Bảng 15.2 (SGK), tốc độ truyền âm trong không khí là', ['1 500 m/s.', '340 m/s.', '3 400 m/s.', '6 100 m/s.'], 'B', 'Không khí: 340 m/s.'),
    mc('B', 'Theo Bảng 15.2 (SGK), trong các môi trường sau, âm truyền nhanh nhất trong', ['không khí.', 'nước.', 'gỗ.', 'thép.'], 'D', 'Thép: 6 100 m/s, lớn nhất trong các môi trường đã cho.'),
    mc('H', 'Tốc độ truyền âm được xác định qua $l_2 - l_1$ mà không qua $l_1$ vì', ['$l_1$ luôn bằng không.', 'vị trí bụng sóng ở miệng ống không trùng chính xác với miệng ống, dùng hiệu $l_2 - l_1$ loại được sai lệch này.', 'tần số âm thay đổi giữa hai lần đo.', '$l_1$ quá dài, không đo được.'], 'B', 'Hiệu $l_2 - l_1$ đúng bằng $\\dfrac{\\lambda}{2}$, không phụ thuộc sai lệch ở miệng ống.'),
    mc('H', 'Khi kéo pit-tông di chuyển dần ra xa loa, độ to của âm nghe được', ['tăng đều.', 'giảm đều.', 'lúc to, lúc nhỏ xen kẽ nhau.', 'không đổi.'], 'C', 'Mỗi khi chiều dài cột khí thoả điều kiện sóng dừng thì âm to nhất, xen giữa là âm nhỏ.'),
    mc('H', 'Nếu tăng tần số của máy phát (tốc độ truyền âm không đổi) thì khoảng cách giữa hai vị trí liên tiếp của pit-tông có âm to nhất', ['tăng.', 'giảm.', 'không đổi.', 'tăng gấp đôi.'], 'B', '$d = \\dfrac{\\lambda}{2} = \\dfrac{v}{2f}$: $f$ tăng thì $d$ giảm.'),
    tf('B', 'Xét dụng cụ và cách tiến hành thí nghiệm đo tốc độ truyền âm.', ['Ống trụ có thước chia độ để đo chiều dài cột không khí.', 'Máy phát tần số phát ra tín hiệu có dạng sin.', 'Tần số âm được điều chỉnh bằng cách di chuyển pit-tông.', 'Âm truyền trong chất rắn nhanh hơn trong chất khí.'], 'DDSD', 'c) Sai: tần số do máy phát tần số quyết định; pit-tông chỉ thay đổi chiều dài cột khí.'),
    tf('H', 'Với tần số 500 Hz, hai vị trí liên tiếp của pit-tông cho âm to nhất ứng với $l_1 = 16{,}5$ cm và $l_2 = 50{,}5$ cm.', ['$d = l_2 - l_1 = 34$ cm.', 'Bước sóng của âm là 34 cm.', 'Tốc độ truyền âm là 340 m/s.', 'Nếu tăng tần số lên 1 000 Hz thì khoảng cách giữa hai vị trí liên tiếp có âm to nhất là 17 cm.'], 'DSDD', 'b) Sai: $\\lambda = 2d = 68$ cm. c) $v = 2df = 340$ m/s. d) $d\' = \\dfrac{v}{2f\'} = 0{,}17$ m.'),
    sa('B', 'Khoảng cách giữa hai vị trí liên tiếp của pit-tông có âm to nhất là 0,34 m; tần số âm là 500 Hz. Tốc độ truyền âm là bao nhiêu mét trên giây (m/s)?', '340', '$v = 2df = 2\\cdot 0{,}34\\cdot 500 = 340$ m/s.'),
    sa('B', 'Âm có bước sóng 0,68 m. Khoảng cách giữa hai vị trí liên tiếp của pit-tông có âm to nhất là bao nhiêu mét (m)?', '0.34', '$d = \\dfrac{\\lambda}{2} = 0{,}34$ m.'),
    sa('B', 'Âm có tần số 440 Hz truyền trong không khí với tốc độ 330 m/s. Bước sóng là bao nhiêu mét (m)? (Làm tròn đến hàng phần trăm.)', '0.75', '$\\lambda = \\dfrac{330}{440} = 0{,}75$ m.'),
    sa('H', 'Ba lần đo $d = l_2 - l_1$ được 33,8 cm; 34,0 cm; 34,2 cm. Giá trị trung bình của $d$ là bao nhiêu xentimét (cm)?', '34', '$\\bar d = \\dfrac{33{,}8 + 34{,}0 + 34{,}2}{3} = 34{,}0$ cm.'),
    sa('H', 'Sai số tỉ đối của phép đo $d$ là 1%, của tần số $f$ là 0,5%. Sai số tỉ đối của tốc độ truyền âm $v = 2df$ là bao nhiêu phần trăm (%)?', '1.5', '$\\delta v = \\delta d + \\delta f = 1\\% + 0{,}5\\% = 1{,}5\\%$.'),
    sa('H', 'Với tần số 500 Hz, hai vị trí liên tiếp của pit-tông có âm to nhất là 16 cm và 50 cm. Bước sóng của âm là bao nhiêu xentimét (cm)?', '68', '$\\lambda = 2(l_2 - l_1) = 2\\cdot 34 = 68$ cm.')
  ]);

  /* PHIẾU 17 – Luyện tập Chương II */
  mk(17, [
    mc('B', 'Trong hệ SI, đơn vị của bước sóng là', ['giây (s).', 'héc (Hz).', 'mét (m).', 'mét trên giây (m/s).'], 'C', 'Bước sóng là một độ dài, đơn vị mét.'),
    mc('B', 'Sóng nào sau đây không phải là sóng cơ?', ['Sóng âm.', 'Sóng trên mặt nước.', 'Sóng vô tuyến.', 'Sóng trên sợi dây đàn hồi.'], 'C', 'Sóng vô tuyến là sóng điện từ.'),
    mc('B', 'Tia hồng ngoại có bước sóng trong chân không nằm trong khoảng', ['từ 0,38 μm đến 0,76 μm.', 'từ 0,76 μm đến 1 mm.', 'từ 1 nm đến 380 nm.', 'từ 30 pm đến 3 nm.'], 'B', 'Tia hồng ngoại: 0,76 μm đến 1 mm.'),
    mc('B', 'Trong thí nghiệm giao thoa ánh sáng, vân tối là nơi hai sóng ánh sáng', ['tăng cường lẫn nhau.', 'triệt tiêu lẫn nhau.', 'có cùng biên độ.', 'không gặp nhau.'], 'B', 'Vạch tối là chỗ hai sóng ánh sáng triệt tiêu lẫn nhau.'),
    mc('B', 'Cường độ sóng được tính bằng công thức', ['$I = \\dfrac{E}{S\\,\\Delta t}$', '$I = E S \\Delta t$', '$I = \\dfrac{E\\,\\Delta t}{S}$', '$I = \\dfrac{S}{E\\,\\Delta t}$'], 'A', '$I = \\dfrac{E}{S\\,\\Delta t}$.'),
    mc('B', 'Để đo tần số của sóng âm trong phòng thí nghiệm, người ta dùng', ['dao động kí điện tử.', 'nhiệt kế.', 'lực kế.', 'vôn kế.'], 'A', 'Dùng dao động kí điện tử đọc chu kì rồi tính tần số.'),
    mc('B', 'Tia tử ngoại có bước sóng trong chân không nằm trong khoảng', ['từ 1 nm đến 380 nm.', 'từ 0,76 μm đến 1 mm.', 'từ 1 mm đến 100 km.', 'từ 0,38 μm đến 0,76 μm.'], 'A', 'Tia tử ngoại: 1 nm đến 380 nm.'),
    mc('H', 'Khi một sóng cơ truyền từ không khí vào nước, đại lượng không thay đổi là', ['tốc độ truyền sóng.', 'bước sóng.', 'tần số sóng.', 'cả tốc độ và bước sóng.'], 'C', 'Tần số sóng bằng tần số nguồn, không đổi khi đổi môi trường; tốc độ và bước sóng thay đổi.'),
    mc('H', 'Sóng dừng trên một sợi dây được giải thích là kết quả của', ['sự giao thoa giữa sóng tới và sóng phản xạ.', 'sự tắt dần của sóng.', 'sự khúc xạ của sóng.', 'sự truyền thẳng của sóng.'], 'A', 'Sóng dừng là tổng hợp (giao thoa) của sóng tới và sóng phản xạ.'),
    mc('H', 'Các bức xạ được sắp xếp theo thứ tự tần số tăng dần là', ['sóng vô tuyến, tia hồng ngoại, tia tử ngoại, tia X.', 'tia X, tia tử ngoại, tia hồng ngoại, sóng vô tuyến.', 'tia hồng ngoại, sóng vô tuyến, tia X, tia tử ngoại.', 'tia tử ngoại, tia X, sóng vô tuyến, tia hồng ngoại.'], 'A', 'Bước sóng giảm dần thì tần số tăng dần: vô tuyến, hồng ngoại, tử ngoại, tia X.'),
    tf('B', 'Xét các loại sóng trong Chương II.', ['Sóng âm truyền trong không khí là sóng dọc.', 'Sóng điện từ là sóng ngang.', 'Sóng cơ truyền được trong chân không.', 'Ánh sáng nhìn thấy là sóng điện từ.'], 'DDSD', 'c) Sai: sóng cơ cần môi trường đàn hồi, không truyền được trong chân không.'),
    tf('H', 'Một sợi dây dài 1 m có hai đầu cố định, đang có sóng dừng với 5 nút sóng (kể cả hai đầu); tần số sóng là 40 Hz.', ['Trên dây có 4 bụng sóng.', 'Bước sóng là 0,5 m.', 'Tốc độ truyền sóng trên dây là 20 m/s.', 'Khoảng cách giữa một nút và bụng liền kề là 25 cm.'], 'DDDS', 'a) 5 nút thì 4 bụng. b) $L = 4\\cdot\\dfrac{\\lambda}{2}$ nên $\\lambda = 0{,}5$ m. c) $v = \\lambda f = 20$ m/s. d) Sai: $\\dfrac{\\lambda}{4} = 12{,}5$ cm.'),
    sa('B', 'Một sóng có tần số 50 Hz, tốc độ truyền 25 m/s. Bước sóng là bao nhiêu mét (m)?', '0.5', '$\\lambda = \\dfrac{v}{f} = 0{,}5$ m.'),
    sa('B', 'Một sóng điện từ có tần số 300 MHz truyền trong chân không. Bước sóng là bao nhiêu mét (m)?', '1', '$\\lambda = \\dfrac{c}{f} = \\dfrac{3\\cdot 10^{8}}{3\\cdot 10^{8}} = 1$ m.'),
    sa('B', 'Trong thí nghiệm Young, khoảng vân là 2 mm. Khoảng cách giữa 5 vân sáng liên tiếp là bao nhiêu milimét (mm)?', '8', '5 vân sáng liên tiếp có 4 khoảng vân: $4i = 8$ mm.'),
    sa('H', 'Thí nghiệm Young với $a = 1$ mm, $D = 2$ m, $\\lambda = 0{,}6$ μm. Vân tối thứ ba (tính từ vân trung tâm) cách vân trung tâm bao nhiêu milimét (mm)?', '3', '$i = 1{,}2$ mm; vân tối thứ ba ứng với $k = 2$: $x = \\left(2 + \\dfrac{1}{2}\\right)i = 3$ mm.'),
    sa('H', 'Hai nguồn kết hợp cùng pha trên mặt nước. Điểm M cách hai nguồn 16 cm và 20 cm nằm trên vân cực đại bậc 2. Bước sóng là bao nhiêu xentimét (cm)?', '2', '$d_2 - d_1 = 2\\lambda = 4$ cm nên $\\lambda = 2$ cm.'),
    sa('H', 'Một ống sáo được coi như ống có một đầu kín, một đầu hở, cột khí dài 17 cm. Tốc độ truyền âm là 340 m/s. Tần số âm cơ bản là bao nhiêu héc (Hz)?', '500', '$L = \\dfrac{\\lambda}{4}$ nên $\\lambda = 0{,}68$ m; $f = \\dfrac{v}{\\lambda} = 500$ Hz.')
  ]);

  /* PHIẾU 18 – Ôn tập Chương II */
  mk(18, [
    mc('B', 'Chu kì của sóng bằng', ['chu kì dao động của phần tử sóng.', 'thời gian sóng truyền hết môi trường.', 'quãng đường sóng truyền trong 1 s.', 'nghịch đảo của bước sóng.'], 'A', 'Chu kì sóng chính bằng chu kì dao động của phần tử sóng.'),
    mc('B', 'Sóng dọc là sóng trong đó các phần tử của môi trường dao động theo phương', ['vuông góc với phương truyền sóng.', 'trùng với phương truyền sóng.', 'thẳng đứng.', 'bất kì.'], 'B', 'Định nghĩa sóng dọc.'),
    mc('B', 'Theo SGK, sóng vi ba có bước sóng trong chân không nằm trong khoảng', ['từ 1 mm đến 1 m.', 'từ 1 m đến 100 km.', 'từ 0,38 μm đến 0,76 μm.', 'từ 1 nm đến 380 nm.'], 'A', 'Sóng vi ba: 1 mm đến 1 m.'),
    mc('B', 'Tia X được ứng dụng để', ['sưởi ấm.', 'chụp, chiếu điện trong y học và tìm khuyết tật trong vật đúc kim loại.', 'phát thanh.', 'điều khiển từ xa ti vi.'], 'B', 'Tia X dùng trong chẩn đoán y học và kiểm tra khuyết tật vật đúc.'),
    mc('B', 'Trong thí nghiệm Young, vị trí vân tối được xác định bởi ($k = 0, \\pm 1, \\pm 2, \\ldots$)', ['$x_t = k\\dfrac{\\lambda D}{a}$', '$x_t = \\left(k + \\dfrac{1}{2}\\right)\\dfrac{\\lambda D}{a}$', '$x_t = \\left(k + \\dfrac{1}{2}\\right)\\dfrac{\\lambda a}{D}$', '$x_t = 2k\\dfrac{\\lambda D}{a}$'], 'B', '$x_t = \\left(k + \\dfrac{1}{2}\\right)\\dfrac{\\lambda D}{a}$.'),
    mc('B', 'Trong sóng dừng, những điểm luôn đứng yên gọi là', ['bụng sóng.', 'nút sóng.', 'đỉnh sóng.', 'nguồn sóng.'], 'B', 'Điểm luôn đứng yên là nút sóng.'),
    mc('B', 'Tốc độ truyền sóng là', ['tốc độ dao động cực đại của phần tử môi trường.', 'tốc độ lan truyền dao động trong không gian.', 'tốc độ của nguồn sóng.', 'tần số của sóng.'], 'B', 'Tốc độ truyền sóng là tốc độ lan truyền dao động (biến dạng) trong không gian.'),
    mc('H', 'Điểm khác nhau giữa sóng âm và sóng ánh sáng là', ['sóng âm truyền được trong chân không, ánh sáng thì không.', 'sóng âm không truyền được trong chân không, ánh sáng thì truyền được.', 'sóng âm là sóng ngang, ánh sáng là sóng dọc.', 'sóng âm không mang năng lượng.'], 'B', 'Sóng âm là sóng cơ, cần môi trường; ánh sáng là sóng điện từ, truyền được trong chân không.'),
    mc('H', 'Trong thí nghiệm Young, giữ nguyên $a$ và $D$, thay ánh sáng đỏ bằng ánh sáng tím thì khoảng vân', ['tăng.', 'giảm.', 'không đổi.', 'bằng không.'], 'B', 'Ánh sáng tím có bước sóng nhỏ hơn ánh sáng đỏ; $i = \\dfrac{\\lambda D}{a}$ giảm.'),
    mc('H', 'Dây đàn có hai đầu cố định phát âm cơ bản có tần số $f$. Khi trên dây có sóng dừng với 2 bụng sóng, tần số âm là', ['$\\dfrac{f}{2}$', '$f$', '$2f$', '$4f$'], 'C', '$f_n = n\\dfrac{v}{2L}$; với $n = 2$ thì $f_2 = 2f$.'),
    tf('B', 'Xét kiến thức của Chương II. Sóng.', ['Sóng truyền năng lượng mà không mang theo các phần tử vật chất.', 'Tia gamma có bước sóng ngắn nhất trong thang sóng điện từ.', 'Tại nơi hai sóng kết hợp gặp nhau cùng pha, biên độ dao động cực tiểu.', 'Trong sóng dừng, khoảng cách giữa hai bụng sóng liên tiếp bằng nửa bước sóng.'], 'DDSD', 'c) Sai: cùng pha thì biên độ cực đại.'),
    tf('H', 'Một sóng ngang hình sin truyền trên sợi dây với tần số 2 Hz. Trên đồ thị $(u - x)$, biên độ là 4 cm và khoảng cách theo phương truyền giữa một đỉnh sóng và hõm sóng liền kề là 25 cm.', ['Biên độ sóng là 4 cm.', 'Bước sóng là 25 cm.', 'Tốc độ truyền sóng là 1 m/s.', 'Hai điểm trên phương truyền sóng cách nhau 25 cm dao động ngược pha.'], 'DSDD', 'b) Sai: đỉnh và hõm liền kề cách nhau $\\dfrac{\\lambda}{2}$ nên $\\lambda = 50$ cm. c) $v = \\lambda f = 1$ m/s. d) 25 cm $= \\dfrac{\\lambda}{2}$: ngược pha.'),
    sa('B', 'Một sóng có chu kì 0,02 s. Tần số của sóng là bao nhiêu héc (Hz)?', '50', '$f = \\dfrac{1}{T} = 50$ Hz.'),
    sa('B', 'Âm có bước sóng 2 m truyền trong không khí với tốc độ 340 m/s. Tần số của âm là bao nhiêu héc (Hz)?', '170', '$f = \\dfrac{v}{\\lambda} = 170$ Hz.'),
    sa('B', 'Ánh sáng có bước sóng 0,6 μm trong chân không có tần số $x\\cdot 10^{14}$ Hz. Tìm $x$.', '5', '$f = \\dfrac{c}{\\lambda} = \\dfrac{3\\cdot 10^{8}}{0{,}6\\cdot 10^{-6}} = 5\\cdot 10^{14}$ Hz.'),
    sa('H', 'Thí nghiệm Young với $a = 1$ mm, $D = 2$ m; khoảng cách giữa 6 vân sáng liên tiếp là 5 mm. Bước sóng ánh sáng là bao nhiêu micrômét (μm)?', '0.5', '$5i = 5$ mm nên $i = 1$ mm; $\\lambda = \\dfrac{ia}{D} = 0{,}5$ μm.'),
    sa('H', 'Sợi dây dài 90 cm có hai đầu cố định, có sóng dừng với 3 bụng sóng; tốc độ truyền sóng trên dây là 24 m/s. Tần số sóng là bao nhiêu héc (Hz)?', '40', '$L = 3\\cdot\\dfrac{\\lambda}{2}$ nên $\\lambda = 0{,}6$ m; $f = \\dfrac{v}{\\lambda} = 40$ Hz.'),
    sa('H', 'Hai nguồn kết hợp cùng pha $S_1$, $S_2$ cách nhau 9 cm trên mặt nước, bước sóng 1,5 cm. Số điểm dao động với biên độ cực đại trên đoạn $S_1S_2$ (không kể hai nguồn) là bao nhiêu?', '11', 'Cực đại thoả $-S_1S_2 < k\\lambda < S_1S_2$: $-6 < k < 6$, có 11 giá trị của $k$.')
  ]);
})();

/* ----- Đề ôn tập học kì theo cấu trúc thi tốt nghiệp THPT 2025: 18 TN + 4 Đ/S + 6 TLN ----- */
(function () {
  function mk(pid, list) { BANK[pid] = list.map(function (q, i) { q.id = 'p' + pid + 'q' + (i + 1); return q; }); }
  function mc(level, text, options, key, explain) { return { type: 'mc', level: level, text: text, options: options, key: 'ABCD'.indexOf(key), explain: explain }; }
  function tf(level, text, statements, key, explain) { return { type: 'tf', level: level, text: text, statements: statements, key: key.split('').map(function (c) { return c === 'D'; }), explain: explain }; }
  function sa(level, text, key, explain) { return { type: 'sa', level: level, text: text, key: key, explain: explain }; }

  /* PHIẾU 19 – Ôn tập học kì I, Đề 1 (Chương I, II) */
  mk(19, [
    mc('B', 'Dao động điều hoà là dao động trong đó li độ của vật là', ['một hàm bậc nhất của thời gian.', 'một hàm cosin (hay sin) của thời gian.', 'một hàm bậc hai của thời gian.', 'không đổi theo thời gian.'], 'B', 'Dao động điều hoà: $x = A\\cos(\\omega t + \\varphi)$.'),
    mc('B', 'Trong phương trình dao động điều hoà $x = A\\cos(\\omega t + \\varphi)$, đại lượng $\\omega$ được gọi là', ['biên độ.', 'pha ban đầu.', 'tần số góc.', 'pha của dao động.'], 'C', '$\\omega$ là tần số góc, đơn vị rad/s.'),
    mc('B', 'Chu kì của dao động điều hoà là', ['khoảng thời gian để vật thực hiện một dao động toàn phần.', 'số dao động toàn phần vật thực hiện trong một giây.', 'khoảng thời gian vật đi từ vị trí cân bằng ra biên.', 'quãng đường vật đi được trong một giây.'], 'A', 'Chu kì $T$ là thời gian thực hiện một dao động toàn phần.'),
    mc('B', 'Trong dao động điều hoà, vận tốc của vật biến thiên điều hoà', ['cùng pha với li độ.', 'ngược pha với li độ.', 'sớm pha $\\dfrac{\\pi}{2}$ so với li độ.', 'trễ pha $\\dfrac{\\pi}{2}$ so với li độ.'], 'C', '$v = x\' = -\\omega A\\sin(\\omega t + \\varphi) = \\omega A\\cos(\\omega t + \\varphi + \\dfrac{\\pi}{2})$.'),
    mc('B', 'Hệ thức liên hệ giữa gia tốc $a$ và li độ $x$ của vật dao động điều hoà với tần số góc $\\omega$ là', ['$a = \\omega x$', '$a = -\\omega x$', '$a = \\omega^2 x$', '$a = -\\omega^2 x$'], 'D', 'Gia tốc luôn ngược dấu và tỉ lệ với li độ: $a = -\\omega^2 x$.'),
    mc('B', 'Một con lắc lò xo có độ cứng $k$ dao động điều hoà với biên độ $A$. Cơ năng của con lắc là', ['$W = kA$', '$W = \\dfrac{1}{2}kA^2$', '$W = \\dfrac{1}{2}kA$', '$W = kA^2$'], 'B', '$W = \\dfrac{1}{2}kA^2$, không đổi theo thời gian.'),
    mc('B', 'Dao động tắt dần là dao động có', ['biên độ giảm dần theo thời gian.', 'tần số tăng dần theo thời gian.', 'biên độ không đổi theo thời gian.', 'chu kì tăng dần theo thời gian.'], 'A', 'Do lực cản, cơ năng và biên độ giảm dần.'),
    mc('B', 'Hiện tượng cộng hưởng xảy ra khi', ['tần số của lực cưỡng bức lớn hơn tần số riêng của hệ.', 'tần số của lực cưỡng bức bằng tần số riêng của hệ.', 'biên độ lực cưỡng bức bằng biên độ dao động.', 'lực cản của môi trường rất lớn.'], 'B', 'Cộng hưởng: $f = f_0$, biên độ dao động cưỡng bức đạt cực đại.'),
    mc('B', 'Sóng dọc truyền được trong', ['chất rắn, chất lỏng và chất khí.', 'chỉ chất rắn.', 'chỉ chất rắn và bề mặt chất lỏng.', 'chân không.'], 'A', 'Sóng dọc truyền được trong cả ba môi trường rắn, lỏng, khí.'),
    mc('B', 'Phát biểu nào sau đây về sóng điện từ là đúng?', ['Sóng điện từ là sóng dọc.', 'Sóng điện từ không truyền được trong chân không.', 'Sóng điện từ là sóng ngang và truyền được trong chân không.', 'Sóng điện từ chỉ truyền được trong chất rắn.'], 'C', 'Sóng điện từ là sóng ngang, truyền được trong chân không với tốc độ $c$.'),
    mc('H', 'Một vật dao động điều hoà với biên độ 5 cm. Quãng đường vật đi được trong một chu kì là', ['5 cm.', '10 cm.', '15 cm.', '20 cm.'], 'D', 'Trong một chu kì vật đi quãng đường $4A = 20$ cm.'),
    mc('H', 'Một vật dao động điều hoà theo phương trình $x = 4\\cos(2\\pi t + \\dfrac{\\pi}{3})$ (cm). Tần số dao động của vật là', ['0,5 Hz.', '1 Hz.', '2 Hz.', '$2\\pi$ Hz.'], 'B', '$f = \\dfrac{\\omega}{2\\pi} = \\dfrac{2\\pi}{2\\pi} = 1$ Hz.'),
    mc('H', 'Một con lắc lò xo gồm lò xo có độ cứng 100 N/m và vật nặng khối lượng 250 g. Chu kì dao động của con lắc là', ['$\\dfrac{\\pi}{10}$ s.', '$\\dfrac{\\pi}{20}$ s.', '$\\dfrac{\\pi}{5}$ s.', '$20$ s.'], 'A', '$\\omega = \\sqrt{\\dfrac{k}{m}} = 20$ rad/s; $T = \\dfrac{2\\pi}{\\omega} = \\dfrac{\\pi}{10}$ s.'),
    mc('H', 'Trên một phương truyền sóng, khoảng cách ngắn nhất giữa hai điểm dao động ngược pha nhau là', ['$\\dfrac{\\lambda}{4}$', '$\\dfrac{\\lambda}{2}$', '$\\lambda$', '$2\\lambda$'], 'B', 'Ngược pha khi $d = (k + \\dfrac{1}{2})\\lambda$; nhỏ nhất là $\\dfrac{\\lambda}{2}$.'),
    mc('H', 'Trong thí nghiệm Young về giao thoa ánh sáng, nếu giữ nguyên bước sóng và khoảng cách từ hai khe đến màn, tăng khoảng cách giữa hai khe lên 2 lần thì khoảng vân', ['tăng 2 lần.', 'giảm 2 lần.', 'không đổi.', 'giảm 4 lần.'], 'B', '$i = \\dfrac{\\lambda D}{a}$ nên $a$ tăng 2 lần thì $i$ giảm 2 lần.'),
    mc('H', 'Khi có sóng dừng trên một sợi dây, khoảng cách giữa hai nút sóng liên tiếp bằng', ['một bước sóng.', 'nửa bước sóng.', 'một phần tư bước sóng.', 'hai bước sóng.'], 'B', 'Hai nút liên tiếp cách nhau $\\dfrac{\\lambda}{2}$.'),
    mc('V', 'Một vật dao động điều hoà với biên độ 10 cm và tần số góc 10 rad/s. Khi vật ở li độ 6 cm thì tốc độ của vật là', ['60 cm/s.', '80 cm/s.', '100 cm/s.', '40 cm/s.'], 'B', '$v = \\omega\\sqrt{A^2 - x^2} = 10\\sqrt{10^2 - 6^2} = 80$ cm/s.'),
    mc('V', 'Một sợi dây dài 1,2 m, hai đầu cố định, có sóng dừng với 3 bụng sóng. Tốc độ truyền sóng trên dây là 24 m/s. Tần số của sóng là', ['10 Hz.', '20 Hz.', '30 Hz.', '60 Hz.'], 'C', '$\\ell = 3\\dfrac{\\lambda}{2} \\Rightarrow \\lambda = 0{,}8$ m; $f = \\dfrac{v}{\\lambda} = 30$ Hz.'),
    tf('B', 'Một vật dao động điều hoà theo phương trình $x = 6\\cos(4\\pi t)$ (cm).', ['Biên độ dao động của vật là 6 cm.', 'Tần số dao động của vật là 4 Hz.', 'Tại thời điểm $t = 0$, vật ở vị trí biên dương.', 'Chu kì dao động của vật là 0,5 s.'], 'DSDD', '$A = 6$ cm; $\\omega = 4\\pi$ rad/s nên $f = 2$ Hz, $T = 0{,}5$ s; $t = 0$: $x = 6$ cm (biên dương).'),
    tf('H', 'Một con lắc lò xo nằm ngang có độ cứng 40 N/m dao động điều hoà với biên độ 5 cm, bỏ qua mọi ma sát.', ['Cơ năng của con lắc là 0,05 J.', 'Khi vật qua vị trí cân bằng, động năng của vật bằng cơ năng.', 'Khi vật ở li độ 2,5 cm thì động năng bằng thế năng.', 'Động năng và thế năng biến thiên tuần hoàn với chu kì bằng chu kì dao động của vật.'], 'DDSS', '$W = \\dfrac{1}{2}kA^2 = 0{,}05$ J. Ở $x = \\dfrac{A}{2}$: $W_t = \\dfrac{W}{4}$, $W_đ = 3W_t$. Động năng, thế năng biến thiên với chu kì $\\dfrac{T}{2}$.'),
    tf('V', 'Một sóng cơ truyền trên mặt nước với tần số 10 Hz và tốc độ 40 cm/s.', ['Bước sóng là 4 cm.', 'Hai điểm trên cùng một phương truyền sóng cách nhau 2 cm dao động cùng pha.', 'Trong 2 s, sóng truyền đi được 80 cm.', 'Điểm trên phương truyền sóng cách nguồn 6 cm dao động trễ pha $3\\pi$ so với nguồn.'], 'DSDD', '$\\lambda = \\dfrac{v}{f} = 4$ cm; $d = 2$ cm $= \\dfrac{\\lambda}{2}$: ngược pha; $s = vt = 80$ cm; $\\Delta\\varphi = \\dfrac{2\\pi d}{\\lambda} = 3\\pi$.'),
    tf('V', 'Trong thí nghiệm Young về giao thoa ánh sáng, khoảng cách giữa hai khe là 1 mm, khoảng cách từ hai khe đến màn là 2 m, ánh sáng đơn sắc có bước sóng 0,5 μm.', ['Khoảng vân là 1 mm.', 'Vân sáng bậc 3 cách vân sáng trung tâm 3 mm.', 'Vân tối thứ 2 cách vân sáng trung tâm 2 mm.', 'Nếu dịch màn ra xa hai khe thêm 0,5 m thì khoảng vân là 1,25 mm.'], 'DDSD', '$i = \\dfrac{\\lambda D}{a} = 1$ mm; $x_{s3} = 3i = 3$ mm; vân tối thứ 2: $x = 1{,}5i = 1{,}5$ mm; $D = 2{,}5$ m thì $i = 1{,}25$ mm.'),
    sa('H', 'Một con lắc lò xo gồm vật nặng 100 g và lò xo có độ cứng 40 N/m. Chu kì dao động của con lắc là bao nhiêu giây? (Làm tròn kết quả đến chữ số hàng phần trăm.)', '0.31', '$T = 2\\pi\\sqrt{\\dfrac{m}{k}} = 2\\pi\\sqrt{\\dfrac{0{,}1}{40}} \\approx 0{,}31$ s.'),
    sa('H', 'Một sóng âm có tần số 440 Hz truyền trong không khí với tốc độ 330 m/s. Bước sóng của sóng âm này là bao nhiêu mét?', '0.75', '$\\lambda = \\dfrac{v}{f} = \\dfrac{330}{440} = 0{,}75$ m.'),
    sa('V', 'Một vật dao động điều hoà với biên độ 4 cm và chu kì 0,5 s. Tốc độ cực đại của vật là bao nhiêu cm/s? (Làm tròn kết quả đến hàng đơn vị.)', '50', '$v_{max} = \\omega A = \\dfrac{2\\pi}{0{,}5}\\cdot 4 = 16\\pi \\approx 50$ cm/s.'),
    sa('V', 'Một con lắc lò xo có độ cứng 100 N/m dao động điều hoà với biên độ 6 cm. Khi vật ở li độ 3 cm thì động năng của vật là bao nhiêu mJ?', '135', '$W_đ = \\dfrac{1}{2}k(A^2 - x^2) = \\dfrac{1}{2}\\cdot 100\\cdot(0{,}06^2 - 0{,}03^2) = 0{,}135$ J $= 135$ mJ.'),
    sa('V', 'Một sợi dây đàn dài 0,6 m, hai đầu cố định, dao động với tần số 100 Hz thì trên dây có sóng dừng với 4 bụng sóng. Tốc độ truyền sóng trên dây là bao nhiêu m/s?', '30', '$\\ell = 4\\dfrac{\\lambda}{2} \\Rightarrow \\lambda = 0{,}3$ m; $v = \\lambda f = 30$ m/s.'),
    sa('V', 'Trong thí nghiệm Young, khoảng cách giữa hai khe là 0,5 mm, khoảng cách từ hai khe đến màn là 1,5 m. Khoảng cách giữa 5 vân sáng liên tiếp là 6 mm. Bước sóng ánh sáng dùng trong thí nghiệm là bao nhiêu μm?', '0.5', '5 vân sáng liên tiếp: $4i = 6$ mm $\\Rightarrow i = 1{,}5$ mm; $\\lambda = \\dfrac{ia}{D} = \\dfrac{1{,}5\\cdot 0{,}5}{1{,}5\\cdot 10^3}$ mm $= 0{,}5$ μm.')
  ]);

  /* PHIẾU 20 – Ôn tập học kì I, Đề 2 (Chương I, II) */
  mk(20, [
    mc('B', 'Trong hệ SI, đơn vị của tần số góc là', ['Hz.', 'rad/s.', 's.', 'rad.'], 'B', 'Tần số góc $\\omega$ có đơn vị rad/s.'),
    mc('B', 'Pha ban đầu $\\varphi$ của dao động điều hoà cho biết', ['biên độ dao động của vật.', 'trạng thái dao động của vật tại thời điểm $t = 0$.', 'chu kì dao động của vật.', 'tốc độ cực đại của vật.'], 'B', '$\\varphi$ xác định li độ và chiều chuyển động của vật lúc $t = 0$.'),
    mc('B', 'Đồ thị li độ – thời gian của một vật dao động điều hoà có dạng', ['đường thẳng.', 'đường parabol.', 'đường hình sin.', 'đường hypebol.'], 'C', 'Li độ là hàm cosin của thời gian nên đồ thị là đường hình sin.'),
    mc('B', 'Khi vật dao động điều hoà đi tới vị trí biên thì', ['vận tốc cực đại, gia tốc bằng 0.', 'vận tốc bằng 0, gia tốc có độ lớn cực đại.', 'vận tốc và gia tốc đều bằng 0.', 'vận tốc và gia tốc đều cực đại.'], 'B', 'Ở biên: $v = 0$, $|a| = \\omega^2 A$ cực đại.'),
    mc('B', 'Trong dao động điều hoà của con lắc lò xo (bỏ qua ma sát), đại lượng không đổi theo thời gian là', ['li độ.', 'động năng.', 'thế năng.', 'cơ năng.'], 'D', 'Bỏ qua ma sát, cơ năng được bảo toàn.'),
    mc('B', 'Nguyên nhân gây ra dao động tắt dần là', ['lực cản của môi trường.', 'trọng lực tác dụng lên vật.', 'lực đàn hồi của lò xo.', 'quán tính của vật.'], 'A', 'Lực cản làm cơ năng chuyển dần thành nhiệt năng.'),
    mc('B', 'Sóng cơ không truyền được trong', ['chất rắn.', 'chất lỏng.', 'chất khí.', 'chân không.'], 'D', 'Sóng cơ cần môi trường vật chất để truyền.'),
    mc('B', 'Trong các bức xạ sau, bức xạ có bước sóng ngắn nhất là', ['tia tử ngoại.', 'tia X.', 'tia gamma.', 'ánh sáng nhìn thấy.'], 'C', 'Trong thang sóng điện từ, tia gamma có bước sóng ngắn nhất.'),
    mc('B', 'Hai nguồn kết hợp là hai nguồn dao động', ['cùng biên độ.', 'cùng phương, cùng tần số và có hiệu số pha không đổi theo thời gian.', 'cùng pha ban đầu và khác tần số.', 'có cùng năng lượng.'], 'B', 'Điều kiện để có giao thoa ổn định.'),
    mc('B', 'Trong sóng dừng, những điểm luôn đứng yên được gọi là', ['bụng sóng.', 'nút sóng.', 'nguồn sóng.', 'đỉnh sóng.'], 'B', 'Điểm luôn đứng yên là nút sóng.'),
    mc('H', 'Một vật dao động điều hoà theo phương trình $x = 5\\cos(\\pi t)$ (cm). Li độ của vật tại thời điểm $t = 1$ s là', ['5 cm.', '0 cm.', '–5 cm.', '2,5 cm.'], 'C', '$x = 5\\cos\\pi = -5$ cm.'),
    mc('H', 'Chu kì dao động nhỏ của con lắc đơn là $T = 2\\pi\\sqrt{\\dfrac{\\ell}{g}}$. Nếu tăng chiều dài dây treo lên 4 lần thì chu kì', ['tăng 4 lần.', 'tăng 2 lần.', 'giảm 2 lần.', 'không đổi.'], 'B', '$T \\sim \\sqrt{\\ell}$ nên $\\ell$ tăng 4 lần thì $T$ tăng 2 lần.'),
    mc('H', 'Một vật dao động điều hoà có tốc độ cực đại 20 cm/s và biên độ 4 cm. Tần số góc của dao động là', ['5 rad/s.', '80 rad/s.', '0,2 rad/s.', '10 rad/s.'], 'A', '$\\omega = \\dfrac{v_{max}}{A} = \\dfrac{20}{4} = 5$ rad/s.'),
    mc('H', 'Một sóng có tần số 50 Hz; khoảng cách giữa hai đỉnh sóng liên tiếp là 2 cm. Tốc độ truyền sóng là', ['25 cm/s.', '1 m/s.', '50 cm/s.', '2 m/s.'], 'B', '$\\lambda = 2$ cm; $v = \\lambda f = 100$ cm/s $= 1$ m/s.'),
    mc('H', 'Một sóng điện từ có tần số 100 MHz truyền trong chân không. Bước sóng của nó là', ['0,3 m.', '3 m.', '30 m.', '300 m.'], 'B', '$\\lambda = \\dfrac{c}{f} = \\dfrac{3\\cdot 10^8}{10^8} = 3$ m.'),
    mc('H', 'Trong giao thoa sóng nước với hai nguồn cùng pha, điểm M có hiệu đường đi $d_2 - d_1 = 2\\lambda$ là điểm', ['dao động với biên độ cực đại.', 'đứng yên.', 'dao động với biên độ bằng biên độ một nguồn.', 'không xác định được.'], 'A', 'Hai nguồn cùng pha: cực đại khi $d_2 - d_1 = k\\lambda$.'),
    mc('V', 'Một con lắc lò xo dao động điều hoà với biên độ 8 cm. Động năng của vật bằng 3 lần thế năng khi vật ở li độ', ['$\\pm 2$ cm.', '$\\pm 4$ cm.', '$\\pm 4\\sqrt{3}$ cm.', '$\\pm 6$ cm.'], 'B', '$W_đ = 3W_t \\Rightarrow W_t = \\dfrac{W}{4} \\Rightarrow x = \\pm\\dfrac{A}{2} = \\pm 4$ cm.'),
    mc('V', 'Trên mặt nước có hai nguồn kết hợp cùng pha $S_1$, $S_2$ cách nhau 10 cm, bước sóng 3 cm. Số điểm dao động với biên độ cực đại trên đoạn $S_1S_2$ là', ['5.', '6.', '7.', '9.'], 'C', '$-\\dfrac{S_1S_2}{\\lambda} < k < \\dfrac{S_1S_2}{\\lambda} \\Rightarrow -3{,}33 < k < 3{,}33$: có 7 giá trị.'),
    tf('B', 'Xét các phát biểu về sóng điện từ.', ['Sóng điện từ là sóng ngang.', 'Sóng điện từ không truyền được trong chân không.', 'Trong chân không, mọi sóng điện từ truyền với tốc độ $c \\approx 3\\cdot 10^8$ m/s.', 'Tia hồng ngoại có bước sóng nhỏ hơn bước sóng của ánh sáng tím.'], 'DSDS', 'Sóng điện từ là sóng ngang, truyền được trong chân không với tốc độ $c$; tia hồng ngoại có bước sóng lớn hơn ánh sáng đỏ.'),
    tf('H', 'Một vật dao động điều hoà theo phương trình $x = 10\\cos(2\\pi t - \\dfrac{\\pi}{2})$ (cm).', ['Biên độ dao động là 10 cm.', 'Tại thời điểm $t = 0$, vật đi qua vị trí cân bằng.', 'Tại thời điểm $t = 0$, vật chuyển động theo chiều âm.', 'Gia tốc cực đại của vật có độ lớn khoảng 3,95 m/s².'], 'DDSD', '$t = 0$: $x = 0$, $v = -\\omega A\\sin(-\\dfrac{\\pi}{2}) > 0$ nên vật đi theo chiều dương; $a_{max} = \\omega^2 A = 4\\pi^2\\cdot 0{,}1 \\approx 3{,}95$ m/s².'),
    tf('V', 'Một sợi dây AB dài 90 cm, hai đầu cố định, có sóng dừng với tần số 20 Hz; trên dây có 3 bụng sóng.', ['Bước sóng là 60 cm.', 'Tốc độ truyền sóng trên dây là 12 m/s.', 'Trên dây có 3 nút sóng, kể cả A và B.', 'Nếu tăng tần số lên 40 Hz (tốc độ truyền sóng không đổi) thì trên dây có 6 bụng sóng.'], 'DDSD', '$\\ell = 3\\dfrac{\\lambda}{2} \\Rightarrow \\lambda = 60$ cm; $v = 12$ m/s; 3 bụng thì có 4 nút; $f = 40$ Hz: $\\lambda = 30$ cm, $\\ell = 6\\dfrac{\\lambda}{2}$: 6 bụng.'),
    tf('V', 'Một con lắc lò xo gồm vật nặng 200 g và lò xo có độ cứng 80 N/m, dao động điều hoà với biên độ 5 cm.', ['Tần số góc của dao động là 20 rad/s.', 'Cơ năng của con lắc là 0,1 J.', 'Tốc độ cực đại của vật là 1 m/s.', 'Khi vật ở li độ 3 cm, động năng của vật là 0,036 J.'], 'DDDS', '$\\omega = \\sqrt{\\dfrac{80}{0{,}2}} = 20$ rad/s; $W = \\dfrac{1}{2}\\cdot 80\\cdot 0{,}05^2 = 0{,}1$ J; $v_{max} = \\omega A = 1$ m/s; $x = 3$ cm: $W_t = 0{,}036$ J nên $W_đ = 0{,}064$ J.'),
    sa('H', 'Một vật dao động điều hoà thực hiện 30 dao động toàn phần trong 15 s. Tần số dao động của vật là bao nhiêu Hz?', '2', '$f = \\dfrac{30}{15} = 2$ Hz.'),
    sa('H', 'Một bức xạ điện từ có bước sóng 600 nm trong chân không. Tần số của bức xạ này là $x\\cdot 10^{14}$ Hz. Giá trị của $x$ là bao nhiêu?', '5', '$f = \\dfrac{c}{\\lambda} = \\dfrac{3\\cdot 10^8}{6\\cdot 10^{-7}} = 5\\cdot 10^{14}$ Hz.'),
    sa('V', 'Một con lắc lò xo dao động điều hoà với chu kì 0,4 s và biên độ 5 cm. Độ lớn gia tốc cực đại của vật là bao nhiêu m/s²? (Làm tròn kết quả đến chữ số hàng phần mười.)', '12.3', '$\\omega = \\dfrac{2\\pi}{0{,}4} = 5\\pi$ rad/s; $a_{max} = \\omega^2 A = 25\\pi^2\\cdot 0{,}05 \\approx 12{,}3$ m/s².'),
    sa('V', 'Một sóng cơ có tần số 10 Hz truyền với tốc độ 2 m/s. Hai điểm trên cùng một phương truyền sóng cách nhau 25 cm dao động lệch pha nhau $k\\pi$ rad. Giá trị của $k$ là bao nhiêu?', '2.5', '$\\lambda = 0{,}2$ m; $\\Delta\\varphi = \\dfrac{2\\pi d}{\\lambda} = \\dfrac{2\\pi\\cdot 0{,}25}{0{,}2} = 2{,}5\\pi$.'),
    sa('V', 'Trong thí nghiệm Young, ánh sáng có bước sóng 0,6 μm, khoảng cách giữa hai khe là 1,2 mm, khoảng cách từ hai khe đến màn là 2 m. Khoảng cách giữa vân sáng bậc 2 và vân sáng bậc 5 ở cùng một phía vân trung tâm là bao nhiêu mm?', '3', '$i = \\dfrac{\\lambda D}{a} = 1$ mm; khoảng cách $= (5 - 2)i = 3$ mm.'),
    sa('V', 'Một con lắc lò xo có độ cứng 50 N/m dao động điều hoà với cơ năng 0,04 J. Biên độ dao động là bao nhiêu cm?', '4', '$A = \\sqrt{\\dfrac{2W}{k}} = \\sqrt{\\dfrac{0{,}08}{50}} = 0{,}04$ m $= 4$ cm.')
  ]);

  /* PHIẾU 34 – Ôn tập học kì II, Đề 1 (Chương III, IV) */
  mk(34, [
    mc('B', 'Trong hệ SI, đơn vị của điện dung là', ['vôn (V).', 'culông (C).', 'fara (F).', 'ôm (Ω).'], 'C', 'Điện dung đo bằng fara (F).'),
    mc('B', 'Theo định luật Coulomb, lực tương tác giữa hai điện tích điểm đứng yên trong chân không', ['tỉ lệ thuận với khoảng cách giữa chúng.', 'tỉ lệ nghịch với khoảng cách giữa chúng.', 'tỉ lệ thuận với tích độ lớn hai điện tích và tỉ lệ nghịch với bình phương khoảng cách.', 'không phụ thuộc khoảng cách giữa chúng.'], 'C', '$F = k\\dfrac{|q_1q_2|}{r^2}$.'),
    mc('B', 'Cường độ điện trường tại một điểm là đại lượng đặc trưng cho điện trường về', ['khả năng thực hiện công.', 'phương diện tác dụng lực.', 'phương diện năng lượng.', 'tốc độ biến thiên của điện trường.'], 'B', '$\\vec{E} = \\dfrac{\\vec{F}}{q}$ đặc trưng cho điện trường về phương diện tác dụng lực.'),
    mc('B', 'Trong hệ SI, đơn vị của cường độ điện trường là', ['V/m.', 'V·m.', 'N·m.', 'C/m.'], 'A', 'Đơn vị của $E$ là V/m (hoặc N/C).'),
    mc('B', 'Đường sức của điện trường đều là', ['những đường cong kín.', 'những đường thẳng song song, cách đều nhau.', 'những đường tròn đồng tâm.', 'những đường thẳng xuất phát từ một điểm.'], 'B', 'Điện trường đều có đường sức là các đường thẳng song song cách đều.'),
    mc('B', 'Hệ thức liên hệ giữa hiệu điện thế $U$ giữa hai bản phẳng và cường độ điện trường đều $E$ giữa hai bản cách nhau $d$ là', ['$U = \\dfrac{E}{d}$', '$U = Ed$', '$U = \\dfrac{d}{E}$', '$U = Ed^2$'], 'B', '$E = \\dfrac{U}{d}$ nên $U = Ed$.'),
    mc('B', 'Cường độ dòng điện được xác định bằng công thức', ['$I = q\\Delta t$', '$I = \\dfrac{\\Delta q}{\\Delta t}$', '$I = \\dfrac{\\Delta t}{\\Delta q}$', '$I = UR$'], 'B', '$I = \\dfrac{\\Delta q}{\\Delta t}$.'),
    mc('B', 'Biểu thức của định luật Ohm cho đoạn mạch chỉ có điện trở $R$ là', ['$I = \\dfrac{U}{R}$', '$I = UR$', '$I = \\dfrac{R}{U}$', '$U = \\dfrac{I}{R}$'], 'A', 'Định luật Ohm: $I = \\dfrac{U}{R}$.'),
    mc('B', 'Suất điện động của nguồn điện đặc trưng cho', ['khả năng tích điện của nguồn.', 'khả năng thực hiện công của lực lạ bên trong nguồn.', 'điện trở trong của nguồn.', 'cường độ dòng điện qua nguồn.'], 'B', '$\\mathscr{E} = \\dfrac{A}{q}$: công của lực lạ trên một đơn vị điện tích.'),
    mc('B', 'Công suất điện của một đoạn mạch có hiệu điện thế $U$ và cường độ dòng điện $I$ là', ['$P = \\dfrac{U}{I}$', '$P = UI$', '$P = UIt$', '$P = U^2 I$'], 'B', '$P = UI$.'),
    mc('H', 'Khi khoảng cách giữa hai điện tích điểm tăng lên 2 lần thì độ lớn lực tương tác giữa chúng', ['tăng 2 lần.', 'giảm 2 lần.', 'giảm 4 lần.', 'tăng 4 lần.'], 'C', '$F \\sim \\dfrac{1}{r^2}$.'),
    mc('H', 'Một điện tích $q = 2\\cdot 10^{-6}$ C đặt trong điện trường có cường độ 5000 V/m. Độ lớn lực điện tác dụng lên điện tích là', ['$10^{-2}$ N.', '$2{,}5\\cdot 10^{-3}$ N.', '$4\\cdot 10^{-10}$ N.', '$10^{-1}$ N.'], 'A', '$F = |q|E = 2\\cdot 10^{-6}\\cdot 5000 = 10^{-2}$ N.'),
    mc('H', 'Một tụ điện có điện dung 20 μF được mắc vào hiệu điện thế 10 V. Điện tích của tụ là', ['$2\\cdot 10^{-4}$ C.', '$2\\cdot 10^{-5}$ C.', '$2$ C.', '$0{,}5\\cdot 10^{-6}$ C.'], 'A', '$Q = CU = 20\\cdot 10^{-6}\\cdot 10 = 2\\cdot 10^{-4}$ C.'),
    mc('H', 'Dòng điện không đổi có cường độ 2 A chạy qua một dây dẫn trong 10 s. Điện lượng chuyển qua tiết diện thẳng của dây là', ['5 C.', '20 C.', '0,2 C.', '12 C.'], 'B', '$q = It = 20$ C.'),
    mc('H', 'Một nguồn điện có suất điện động 12 V, điện trở trong 1 Ω, mắc với điện trở ngoài 5 Ω thành mạch kín. Cường độ dòng điện trong mạch là', ['2,4 A.', '2 A.', '12 A.', '3 A.'], 'B', '$I = \\dfrac{\\mathscr{E}}{R + r} = \\dfrac{12}{6} = 2$ A.'),
    mc('H', 'Một dây dẫn kim loại đồng chất, tiết diện đều. Nếu tăng chiều dài dây lên 2 lần và giữ nguyên tiết diện thì điện trở của dây', ['giảm 2 lần.', 'tăng 2 lần.', 'tăng 4 lần.', 'không đổi.'], 'B', '$R = \\rho\\dfrac{\\ell}{S}$ tỉ lệ thuận với $\\ell$.'),
    mc('V', 'Hai điện tích điểm $q_1 = q_2 = 4\\cdot 10^{-8}$ C đặt cách nhau 3 cm trong không khí. Độ lớn lực tương tác giữa chúng là', ['$1{,}6\\cdot 10^{-2}$ N.', '$4{,}8\\cdot 10^{-4}$ N.', '$1{,}6\\cdot 10^{-4}$ N.', '$5{,}3\\cdot 10^{-3}$ N.'], 'A', '$F = 9\\cdot 10^9\\cdot\\dfrac{(4\\cdot 10^{-8})^2}{(0{,}03)^2} = 1{,}6\\cdot 10^{-2}$ N.'),
    mc('V', 'Một bóng đèn loại 6 V – 3 W được mắc nối tiếp với điện trở $R$ vào nguồn có hiệu điện thế 9 V (bỏ qua điện trở trong). Để đèn sáng bình thường thì $R$ bằng', ['3 Ω.', '6 Ω.', '12 Ω.', '18 Ω.'], 'B', '$I_{đm} = \\dfrac{P}{U} = 0{,}5$ A; $U_R = 9 - 6 = 3$ V; $R = \\dfrac{3}{0{,}5} = 6$ Ω.'),
    tf('B', 'Xét các phát biểu về tụ điện.', ['Tụ điện là hệ hai vật dẫn đặt gần nhau và ngăn cách nhau bằng một lớp cách điện.', 'Điện dung của tụ điện phụ thuộc vào hiệu điện thế đặt vào hai bản tụ.', 'Năng lượng của tụ điện được tính bằng $W = \\dfrac{1}{2}CU^2$.', 'Khi ghép song song các tụ điện, điện dung tương đương nhỏ hơn điện dung của mỗi tụ.'], 'DSDS', 'Điện dung chỉ phụ thuộc cấu tạo tụ; ghép song song: $C = C_1 + C_2 + \\ldots$ lớn hơn mỗi tụ.'),
    tf('H', 'Một điện tích điểm $Q = 8\\cdot 10^{-9}$ C đặt tại điểm O trong không khí.', ['Vectơ cường độ điện trường tại một điểm M hướng ra xa Q.', 'Cường độ điện trường tại M cách O 3 cm có độ lớn $8\\cdot 10^4$ V/m.', 'Cường độ điện trường tại N cách O 6 cm bằng một nửa cường độ điện trường tại M.', 'Đặt điện tích $q = -2\\cdot 10^{-9}$ C tại M thì lực điện tác dụng lên q có độ lớn $1{,}6\\cdot 10^{-4}$ N và hướng về phía Q.'], 'DDSD', '$Q > 0$ nên $\\vec{E}$ hướng ra xa; $E_M = 9\\cdot 10^9\\cdot\\dfrac{8\\cdot 10^{-9}}{0{,}03^2} = 8\\cdot 10^4$ V/m; $r$ tăng 2 lần thì $E$ giảm 4 lần; $F = |q|E = 1{,}6\\cdot 10^{-4}$ N, $q < 0$ nên lực hướng về Q.'),
    tf('V', 'Hai bản kim loại phẳng song song đặt cách nhau 2 cm, hiệu điện thế giữa hai bản là 100 V. Điện trường giữa hai bản là điện trường đều. Điện tích nguyên tố $e = 1{,}6\\cdot 10^{-19}$ C.', ['Cường độ điện trường giữa hai bản là 5000 V/m.', 'Khi một electron di chuyển từ bản dương sang bản âm, công của lực điện là dương.', 'Khi một proton di chuyển từ bản dương sang bản âm, lực điện thực hiện công $1{,}6\\cdot 10^{-17}$ J.', 'Lực điện tác dụng lên một electron ở giữa hai bản có độ lớn $8\\cdot 10^{-16}$ N.'], 'DSDD', '$E = \\dfrac{U}{d} = 5000$ V/m; electron: $A = qU = -e\\cdot 100 < 0$; proton: $A = eU = 1{,}6\\cdot 10^{-17}$ J; $F = eE = 8\\cdot 10^{-16}$ N.'),
    tf('V', 'Một nguồn điện có suất điện động 12 V, điện trở trong 2 Ω được nối với một biến trở R thành mạch kín.', ['Khi R = 4 Ω, cường độ dòng điện trong mạch là 2 A.', 'Khi R = 4 Ω, hiệu điện thế giữa hai cực của nguồn là 8 V.', 'Khi R = 2 Ω, công suất tiêu thụ trên R lớn nhất và bằng 18 W.', 'Khi tăng R, hiệu điện thế mạch ngoài giảm.'], 'DDDS', '$I = \\dfrac{12}{6} = 2$ A; $U = IR = 8$ V; $R = r$: $I = 3$ A, $P = I^2R = 18$ W (cực đại); $U = \\mathscr{E} - Ir$ tăng khi R tăng.'),
    sa('H', 'Một dòng điện không đổi có cường độ 0,5 A chạy qua một dây dẫn trong 1 phút. Điện lượng chuyển qua tiết diện thẳng của dây là bao nhiêu culông?', '30', '$q = It = 0{,}5\\cdot 60 = 30$ C.'),
    sa('H', 'Một tụ điện có điện dung 5 μF được tích điện ở hiệu điện thế 20 V. Năng lượng của tụ điện là bao nhiêu mJ?', '1', '$W = \\dfrac{1}{2}CU^2 = \\dfrac{1}{2}\\cdot 5\\cdot 10^{-6}\\cdot 400 = 10^{-3}$ J $= 1$ mJ.'),
    sa('V', 'Hai điện tích điểm có độ lớn bằng nhau đặt cách nhau 10 cm trong chân không thì đẩy nhau một lực $9\\cdot 10^{-3}$ N. Độ lớn mỗi điện tích là $x\\cdot 10^{-8}$ C. Giá trị của $x$ là bao nhiêu?', '10', '$q^2 = \\dfrac{Fr^2}{k} = \\dfrac{9\\cdot 10^{-3}\\cdot 0{,}01}{9\\cdot 10^9} = 10^{-14} \\Rightarrow q = 10^{-7}$ C $= 10\\cdot 10^{-8}$ C.'),
    sa('V', 'Một điện tích $q = 5\\cdot 10^{-6}$ C di chuyển 4 cm dọc theo một đường sức, cùng chiều đường sức, trong điện trường đều có cường độ 1000 V/m. Công của lực điện là bao nhiêu mJ?', '0.2', '$A = qEd = 5\\cdot 10^{-6}\\cdot 1000\\cdot 0{,}04 = 2\\cdot 10^{-4}$ J $= 0{,}2$ mJ.'),
    sa('V', 'Một ấm điện loại 220 V – 1000 W được dùng đúng định mức trong 30 phút. Điện năng ấm tiêu thụ là bao nhiêu kW·h?', '0.5', '$A = Pt = 1\\ \\text{kW}\\cdot 0{,}5\\ \\text{h} = 0{,}5$ kW·h.'),
    sa('V', 'Một nguồn điện có suất điện động 6 V, điện trở trong 1 Ω, mạch ngoài gồm hai điện trở $R_1 = 2$ Ω và $R_2 = 3$ Ω mắc nối tiếp. Hiệu điện thế giữa hai đầu $R_2$ là bao nhiêu vôn?', '3', '$I = \\dfrac{6}{2 + 3 + 1} = 1$ A; $U_2 = IR_2 = 3$ V.')
  ]);

  /* PHIẾU 35 – Ôn tập học kì II, Đề 2 (Chương III, IV) */
  mk(35, [
    mc('B', 'Hệ số tỉ lệ $k$ trong định luật Coulomb (trong chân không) có giá trị gần đúng là', ['$9\\cdot 10^{9}$ N·m²/C².', '$9\\cdot 10^{-9}$ N·m²/C².', '$6{,}67\\cdot 10^{-11}$ N·m²/kg².', '$1{,}6\\cdot 10^{-19}$ C.'], 'A', '$k = 9\\cdot 10^9$ N·m²/C².'),
    mc('B', 'Điện trường là', ['môi trường không khí bao quanh điện tích.', 'môi trường bao quanh điện tích, gắn với điện tích và tác dụng lực điện lên điện tích khác đặt trong nó.', 'môi trường dẫn điện.', 'vùng không gian không có điện tích.'], 'B', 'Điện trường tồn tại xung quanh điện tích và tác dụng lực điện lên điện tích khác.'),
    mc('B', 'Điện thế tại một điểm M trong điện trường được xác định bằng', ['$V_M = qW_M$', '$V_M = \\dfrac{W_M}{q}$', '$V_M = \\dfrac{q}{W_M}$', '$V_M = W_M + q$'], 'B', '$V_M = \\dfrac{W_M}{q}$ (hay $\\dfrac{A_{M\\infty}}{q}$).'),
    mc('B', 'Đơn vị của hiệu điện thế là', ['ampe (A).', 'vôn (V).', 'oát (W).', 'jun (J).'], 'B', 'Hiệu điện thế đo bằng vôn.'),
    mc('B', 'Điện dung của tụ điện được xác định bằng công thức', ['$C = QU$', '$C = \\dfrac{U}{Q}$', '$C = \\dfrac{Q}{U}$', '$C = \\dfrac{Q^2}{U}$'], 'C', '$C = \\dfrac{Q}{U}$.'),
    mc('B', 'Chiều quy ước của dòng điện là chiều dịch chuyển có hướng của', ['các electron.', 'các ion âm.', 'các điện tích dương.', 'các nguyên tử.'], 'C', 'Quy ước: chiều dòng điện là chiều dịch chuyển của điện tích dương.'),
    mc('B', 'Điện trở của dây dẫn kim loại', ['giảm khi nhiệt độ tăng.', 'tăng khi nhiệt độ tăng.', 'không phụ thuộc nhiệt độ.', 'bằng 0 ở nhiệt độ phòng.'], 'B', 'Nhiệt độ tăng, các ion dao động mạnh hơn, cản trở electron nhiều hơn.'),
    mc('B', 'Trong hệ SI, đơn vị của điện trở suất là', ['Ω.', 'Ω/m.', 'Ω·m.', 'Ω·m²'], 'C', '$\\rho = \\dfrac{RS}{\\ell}$ có đơn vị Ω·m.'),
    mc('B', 'Một nguồn điện có suất điện động $\\mathscr{E}$, điện trở trong $r$, mắc thành mạch kín có dòng điện $I$. Hiệu điện thế mạch ngoài là', ['$U = \\mathscr{E} + Ir$', '$U = \\mathscr{E} - Ir$', '$U = Ir$', '$U = \\dfrac{\\mathscr{E}}{r}$'], 'B', '$U = \\mathscr{E} - Ir$.'),
    mc('B', 'Nhiệt lượng toả ra trên điện trở $R$ có dòng điện $I$ chạy qua trong thời gian $t$ là', ['$Q = IRt$', '$Q = I^2Rt$', '$Q = IR^2t$', '$Q = \\dfrac{I^2t}{R}$'], 'B', 'Định luật Joule – Lenz: $Q = I^2Rt$.'),
    mc('H', 'Hai điện tích điểm trong chân không tương tác với nhau một lực F. Đặt chúng trong dầu có hằng số điện môi bằng 2 và giữ nguyên khoảng cách thì lực tương tác là', ['2F.', '$\\dfrac{F}{2}$.', '4F.', '$\\dfrac{F}{4}$.'], 'B', '$F\' = \\dfrac{F}{\\varepsilon} = \\dfrac{F}{2}$.'),
    mc('H', 'Hiệu điện thế $U_{MN} = 10$ V. Công của lực điện khi điện tích $q = 2$ μC di chuyển từ M đến N là', ['$2\\cdot 10^{-5}$ J.', '$5\\cdot 10^{-6}$ J.', '$20$ J.', '$2\\cdot 10^{-6}$ J.'], 'A', '$A = qU_{MN} = 2\\cdot 10^{-6}\\cdot 10 = 2\\cdot 10^{-5}$ J.'),
    mc('H', 'Ba tụ điện giống nhau, mỗi tụ có điện dung 6 μF, được ghép nối tiếp. Điện dung của bộ tụ là', ['18 μF.', '2 μF.', '3 μF.', '6 μF.'], 'B', 'Nối tiếp: $\\dfrac{1}{C} = \\dfrac{3}{6} \\Rightarrow C = 2$ μF.'),
    mc('H', 'Một electron chuyển động trong điện trường đều. Lực điện tác dụng lên electron', ['cùng chiều đường sức điện.', 'ngược chiều đường sức điện.', 'vuông góc với đường sức điện.', 'bằng 0.'], 'B', 'Electron mang điện âm nên $\\vec{F} = q\\vec{E}$ ngược chiều $\\vec{E}$.'),
    mc('H', 'Dòng điện có cường độ 1,6 A chạy qua một dây dẫn. Biết $e = 1{,}6\\cdot 10^{-19}$ C. Số electron chuyển qua tiết diện thẳng của dây trong 1 s là', ['$10^{18}$.', '$10^{19}$.', '$1{,}6\\cdot 10^{19}$.', '$2{,}56\\cdot 10^{-19}$.'], 'B', '$N = \\dfrac{It}{e} = \\dfrac{1{,}6}{1{,}6\\cdot 10^{-19}} = 10^{19}$.'),
    mc('H', 'Hai điện trở $R_1 = 4$ Ω và $R_2 = 12$ Ω mắc song song. Điện trở tương đương của đoạn mạch là', ['16 Ω.', '8 Ω.', '3 Ω.', '0,33 Ω.'], 'C', '$R = \\dfrac{R_1R_2}{R_1 + R_2} = \\dfrac{48}{16} = 3$ Ω.'),
    mc('V', 'Mắc một nguồn điện với điện trở $R_1 = 2$ Ω thì dòng điện trong mạch là 2 A; thay bằng điện trở $R_2 = 5$ Ω thì dòng điện là 1 A. Suất điện động và điện trở trong của nguồn là', ['6 V; 1 Ω.', '4 V; 0 Ω.', '5 V; 0,5 Ω.', '7 V; 1,5 Ω.'], 'A', '$\\mathscr{E} = 2(2 + r) = 1(5 + r) \\Rightarrow r = 1$ Ω, $\\mathscr{E} = 6$ V.'),
    mc('V', 'Một bếp điện có điện trở 40 Ω, cường độ dòng điện qua bếp là 5 A. Nhiệt lượng bếp toả ra trong 20 phút là', ['$4\\cdot 10^{3}$ J.', '$2{,}4\\cdot 10^{5}$ J.', '$1{,}2\\cdot 10^{6}$ J.', '$6\\cdot 10^{4}$ J.'], 'C', '$Q = I^2Rt = 25\\cdot 40\\cdot 1200 = 1{,}2\\cdot 10^6$ J.'),
    tf('B', 'Xét các phát biểu về dòng điện và nguồn điện.', ['Dòng điện là dòng chuyển dời có hướng của các hạt mang điện.', 'Trong kim loại, hạt tải điện là các ion dương.', 'Pin điện hoá là một loại nguồn điện.', 'Suất điện động của nguồn điện có đơn vị là ampe.'], 'DSDS', 'Hạt tải điện trong kim loại là electron tự do; suất điện động đo bằng vôn.'),
    tf('H', 'Trong một điện trường đều có cường độ 2000 V/m, hai điểm M, N nằm trên cùng một đường sức, MN = 5 cm, chiều từ M đến N cùng chiều đường sức.', ['Hiệu điện thế $U_{MN} = 100$ V.', 'Điện thế tại M thấp hơn điện thế tại N.', 'Công của lực điện khi điện tích $q = 2\\cdot 10^{-6}$ C dịch chuyển từ M đến N là $2\\cdot 10^{-4}$ J.', 'Khi một electron đi từ M đến N, thế năng điện của nó tăng.'], 'DSDD', '$U_{MN} = Ed = 100$ V $> 0$ nên $V_M > V_N$; $A = qU_{MN} = 2\\cdot 10^{-4}$ J; electron: $A = -eU_{MN} < 0$ nên thế năng tăng.'),
    tf('V', 'Một nguồn điện có suất điện động 9 V, điện trở trong 1 Ω. Mạch ngoài gồm $R_1 = 3$ Ω mắc nối tiếp với đoạn mạch gồm $R_2 = 6$ Ω song song với $R_3 = 3$ Ω.', ['Điện trở mạch ngoài là 5 Ω.', 'Cường độ dòng điện qua nguồn là 1,5 A.', 'Hiệu điện thế giữa hai đầu $R_2$ là 4 V.', 'Công suất của nguồn điện là 13,5 W.'], 'DDSD', '$R_{23} = 2$ Ω, $R_N = 5$ Ω; $I = \\dfrac{9}{6} = 1{,}5$ A; $U_2 = U_{23} = 1{,}5\\cdot 2 = 3$ V; $P = \\mathscr{E}I = 13{,}5$ W.'),
    tf('V', 'Một tụ điện có điện dung 10 μF được mắc vào nguồn có hiệu điện thế 12 V, sau đó ngắt khỏi nguồn.', ['Điện tích của tụ là $1{,}2\\cdot 10^{-4}$ C.', 'Năng lượng của tụ là $7{,}2\\cdot 10^{-4}$ J.', 'Sau khi ngắt khỏi nguồn, điện tích của tụ không đổi.', 'Nối tụ này song song với một tụ giống hệt chưa tích điện thì hiệu điện thế mỗi tụ vẫn là 12 V.'], 'DDDS', '$Q = CU = 1{,}2\\cdot 10^{-4}$ C; $W = \\dfrac{1}{2}CU^2 = 7{,}2\\cdot 10^{-4}$ J; điện tích chia đều cho 2 tụ: $U\' = \\dfrac{Q}{2C} = 6$ V.'),
    sa('H', 'Đặt hiệu điện thế 12 V vào hai đầu một dây dẫn có điện trở 20 Ω. Cường độ dòng điện qua dây là bao nhiêu ampe?', '0.6', '$I = \\dfrac{U}{R} = \\dfrac{12}{20} = 0{,}6$ A.'),
    sa('H', 'Hai điện tích điểm đặt cách nhau một khoảng r thì tương tác với nhau một lực 16 N. Nếu tăng khoảng cách lên 2 lần thì lực tương tác là bao nhiêu niutơn?', '4', '$F \\sim \\dfrac{1}{r^2}$: $F\' = \\dfrac{16}{4} = 4$ N.'),
    sa('V', 'Một dây đồng dài 100 m, tiết diện 1 mm², điện trở suất $1{,}7\\cdot 10^{-8}$ Ω·m. Điện trở của dây là bao nhiêu ôm?', '1.7', '$R = \\rho\\dfrac{\\ell}{S} = 1{,}7\\cdot 10^{-8}\\cdot\\dfrac{100}{10^{-6}} = 1{,}7$ Ω.'),
    sa('V', 'Một điện tích $q = 4\\cdot 10^{-8}$ C di chuyển giữa hai điểm có hiệu điện thế 50 V. Công của lực điện có độ lớn $x\\cdot 10^{-6}$ J. Giá trị của $x$ là bao nhiêu?', '2', '$A = qU = 4\\cdot 10^{-8}\\cdot 50 = 2\\cdot 10^{-6}$ J.'),
    sa('V', 'Một nguồn điện có suất điện động 12 V, điện trở trong 1 Ω, mắc với điện trở ngoài 5 Ω. Hiệu suất của nguồn điện là bao nhiêu phần trăm? (Làm tròn kết quả đến hàng đơn vị.)', '83', '$H = \\dfrac{U}{\\mathscr{E}} = \\dfrac{R}{R + r} = \\dfrac{5}{6} \\approx 83\\%$.'),
    sa('V', 'Một bóng đèn loại 220 V – 100 W được dùng đúng định mức, mỗi ngày 5 giờ. Giá điện là 2000 đồng/kW·h. Tiền điện phải trả trong 30 ngày là bao nhiêu nghìn đồng?', '30', '$A = 0{,}1\\cdot 5\\cdot 30 = 15$ kW·h; tiền $= 15\\cdot 2000 = 30\\,000$ đồng $= 30$ nghìn đồng.')
  ]);
})();
