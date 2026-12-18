/* Lõi đối chiếu hóa đơn đầu vào AMISS vs EF.
   Chạy được cả trong trình duyệt (window.DoiChieu) và Node (module.exports).
   Cần thư viện XLSX (xlsx-js-style) truyền vào. */
(function (root) {
  'use strict';

  /* ---------- Chuyển mã TCVN3 (ABC) sang Unicode ---------- */
  const TCVN3 = {
    '\u00b8': 'á', '\u00b5': 'à', '\u00b6': 'ả', '\u00b7': 'ã', '\u00b9': 'ạ',
    '\u00a8': 'ă', '\u00be': 'ắ', '\u00bb': 'ằ', '\u00bc': 'ẳ', '\u00bd': 'ẵ', '\u00c6': 'ặ',
    '\u00a9': 'â', '\u00ca': 'ấ', '\u00c7': 'ầ', '\u00c8': 'ẩ', '\u00c9': 'ẫ', '\u00cb': 'ậ',
    '\u00ae': 'đ',
    '\u00d0': 'é', '\u00cc': 'è', '\u00ce': 'ẻ', '\u00cf': 'ẽ', '\u00d1': 'ẹ',
    '\u00aa': 'ê', '\u00d5': 'ế', '\u00d2': 'ề', '\u00d3': 'ể', '\u00d4': 'ễ', '\u00d6': 'ệ',
    '\u00dd': 'í', '\u00d7': 'ì', '\u00d8': 'ỉ', '\u00dc': 'ĩ', '\u00de': 'ị',
    '\u00e3': 'ó', '\u00df': 'ò', '\u00e1': 'ỏ', '\u00e2': 'õ', '\u00e4': 'ọ',
    '\u00ab': 'ô', '\u00e8': 'ố', '\u00e5': 'ồ', '\u00e6': 'ổ', '\u00e7': 'ỗ', '\u00e9': 'ộ',
    '\u00ac': 'ơ', '\u00ed': 'ớ', '\u00ea': 'ờ', '\u00eb': 'ở', '\u00ec': 'ỡ', '\u00ee': 'ợ',
    '\u00f3': 'ú', '\u00ef': 'ù', '\u00f1': 'ủ', '\u00f2': 'ũ', '\u00f4': 'ụ',
    '\u00ad': 'ư', '\u00f8': 'ứ', '\u00f5': 'ừ', '\u00f6': 'ử', '\u00f7': 'ữ', '\u00f9': 'ự',
    '\u00fd': 'ý', '\u00fa': 'ỳ', '\u00fb': 'ỷ', '\u00fc': 'ỹ', '\u00fe': 'ỵ',
    '\u00a1': 'Ă', '\u00a2': 'Â', '\u00a7': 'Đ', '\u00a3': 'Ê', '\u00a4': 'Ô', '\u00a5': 'Ơ', '\u00a6': 'Ư'
  };
  // Từ hay bị gõ Unicode lẫn trong chuỗi TCVN3: giữ nguyên, không chuyển mã.
  const UNI_WORDS = new Set(('công ông viên tiên liên biên kiên thiên nhiên quân tân dân nhân xuân thân cân ' +
    'lâm tâm châu sâu quê lê khôi tôn hôn hôm môn thôn').split(' '));
  // Ký tự chỉ xuất hiện khi chuỗi là TCVN3 (không có trong tiếng Việt Unicode)
  const TCVN3_ONLY = /[\u00a1-\u00ae\u00b5-\u00be\u00c6-\u00cb\u00ce-\u00d1\u00d4-\u00d8\u00dc-\u00df\u00e4-\u00e8\u00eb\u00ee\u00ef\u00f1\u00f5-\u00f8\u00fb\u00fc\u00fe]/g;
  function looksTcvn3(s) {
    const t = (s.match(TCVN3_ONLY) || []).length, u = (s.match(/[\u0100-\u1ef9]/g) || []).length;
    return t > 5 && t > u;
  }
  function tcvn3(s) {
    if (typeof s !== 'string' || !s) return s;
    return s.replace(/[^\s()\-,.\/]+/g, w => {
      const lw = w.toLowerCase();
      if (UNI_WORDS.has(lw)) return w;
      let o = '';
      for (const ch of w) o += TCVN3[ch] || ch;
      return o;
    });
  }

  /* ---------- Tiện ích chuẩn hóa ---------- */
  const strip = s => String(s == null ? '' : s).normalize('NFD').replace(/[\u0300-\u036f]/g, '')
    .replace(/đ/g, 'd').replace(/Đ/g, 'D').toLowerCase().replace(/\s+/g, ' ').trim();
  const txt = v => (v == null ? '' : String(v)).replace(/\s+/g, ' ').trim();

  function num(v) {
    if (typeof v === 'number') return isFinite(v) ? v : null;
    let s = txt(v);
    if (!s) return null;
    let neg = /^\(.*\)$/.test(s);
    s = s.replace(/[()\s]/g, '');
    // 1.234.567 hoặc 1,234,567(.89)
    if (/^-?\d{1,3}(\.\d{3})+(,\d+)?$/.test(s)) s = s.replace(/\./g, '').replace(',', '.');
    else s = s.replace(/,/g, '');
    const n = Number(s);
    if (!isFinite(n)) return null;
    return neg ? -n : n;
  }

  // Ngày -> 'YYYY-MM-DD'
  function ymdFromSerial(n) {
    const d = new Date(Math.round((n - 25569) * 86400000));
    return d.toISOString().slice(0, 10);
  }
  function date(v) {
    if (v == null || v === '') return '';
    if (typeof v === 'number') return v > 1000 && v < 80000 ? ymdFromSerial(v) : '';
    if (v instanceof Date) return isNaN(v) ? '' : `${v.getFullYear()}-${String(v.getMonth() + 1).padStart(2, '0')}-${String(v.getDate()).padStart(2, '0')}`;
    const s = txt(v);
    let m = s.match(/^(\d{1,2})[\/\-.](\d{1,2})[\/\-.](\d{4})/);
    if (m) return `${m[3]}-${m[2].padStart(2, '0')}-${m[1].padStart(2, '0')}`;
    m = s.match(/^(\d{4})-(\d{2})-(\d{2})/);
    if (m) return `${m[1]}-${m[2]}-${m[3]}`;
    return '';
  }
  const fmtDate = ymd => ymd ? ymd.slice(8, 10) + '/' + ymd.slice(5, 7) + '/' + ymd.slice(0, 4) : '';
  const fmtNum = n => n == null ? '' : Math.round(n).toLocaleString('vi-VN');
  const fmtMoneyVN = n => (n < 0 ? '−' : '') + Math.round(Math.abs(n)).toLocaleString('vi-VN') + 'đ';

  const invKey = s => { const t = txt(s).toUpperCase().replace(/\s/g, ''); const k = t.replace(/^0+/, ''); return k || (t ? '0' : ''); };
  function mstNorm(s) { return txt(s).toUpperCase().replace(/\s/g, '').replace(/-+$/, ''); }
  const mstRoot = s => mstNorm(s).split('-')[0];

  /* ---------- Đọc file ---------- */
  const COLS = [
    ['stt', n => n === 'stt'],
    ['sohd', n => /^so (hoa don|hd)$/.test(n) || n === 'so hd' || n === 'so hoa don'],
    ['ngay', n => /^ngay( hoa don| hd)?$/.test(n)],
    ['ten', n => /^ten/.test(n)],
    ['mst', n => /^(mst|ma so thue)/.test(n)],
    ['ds', n => /^doanh so/.test(n)],
    ['ts', n => /^thue suat/.test(n)],
    ['thue', n => /^thue gtgt/.test(n) || n === 'tien thue'],
    ['tong', n => /^tong tien/.test(n)],
    ['tt', n => /^trang thai/.test(n)],
    ['lq', n => /lien quan/.test(n)]
  ];

  function readFile(XLSX, buf, fileName) {
    const wb = XLSX.read(buf, { type: 'array', cellDates: false, cellNF: false, cellText: false });
    let best = null;
    for (const sn of wb.SheetNames) {
      const rows = XLSX.utils.sheet_to_json(wb.Sheets[sn], { header: 1, raw: true, defval: '', blankrows: true });
      const r = parseSheet(rows, sn);
      if (r && (!best || r.rows.length > best.rows.length)) best = r;
    }
    if (!best) throw new Error(`Không tìm thấy bảng kê hóa đơn trong file "${fileName}" (cần có cột Số hóa đơn, Ngày, MST, Doanh số, Thuế GTGT).`);
    best.fileName = fileName;
    return best;
  }

  function parseSheet(rows, sheetName) {
    // Phát hiện font TCVN3
    let sample = '';
    for (let i = 0; i < Math.min(rows.length, 60); i++) for (const c of rows[i]) if (typeof c === 'string') sample += c + ' ';
    const isTcvn = looksTcvn3(sample);
    const conv = v => (typeof v === 'string' && isTcvn) ? tcvn3(v) : v;
    rows = rows.map(r => r.map(conv));

    let h = -1, map = null;
    for (let i = 0; i < Math.min(rows.length, 40); i++) {
      const m = {};
      rows[i].forEach((c, j) => {
        const n = strip(c);
        if (!n) return;
        for (const [k, f] of COLS) if (m[k] == null && f(n)) { m[k] = j; break; }
      });
      if (m.sohd != null && m.ds != null && (m.mst != null || m.ngay != null)) { h = i; map = m; break; }
    }
    if (h < 0) return null;
    // EF: cột "Ghi chú" ngay sau Thuế GTGT thực chất là Tổng TT
    if (map.tong == null && map.thue != null && strip(rows[h][map.thue + 1]) === 'ghi chu') map.tong = map.thue + 1;

    const src = map.tt != null ? 'AMISS' : 'EF';
    let period = null;
    for (let i = 0; i < h; i++) for (const c of rows[i]) {
      const m = strip(c).match(/tu ngay (\d{1,2}\/\d{1,2}\/\d{4}) den ngay (\d{1,2}\/\d{1,2}\/\d{4})/);
      if (m) period = { from: date(m[1]), to: date(m[2]) };
    }
    const g = (r, k) => map[k] == null ? '' : r[map[k]];
    const out = [];
    let total = null, maxStt = 0;
    for (let i = h + 1; i < rows.length; i++) {
      const r = rows[i];
      const so = txt(g(r, 'sohd'));
      const ds = num(g(r, 'ds')), thue = num(g(r, 'thue'));
      const first = strip(r.find(c => txt(c) !== '') || '');
      if (/^(tong cong|cong|tong)$/.test(strip(so)) || (!so && ds != null && !txt(g(r, 'mst')) && !txt(g(r, 'ngay')))) {
        if (ds != null || thue != null) total = { ds: ds || 0, thue: thue || 0 };
        if (out.length) break; else continue;
      }
      if (!so || (ds == null && thue == null)) continue;
      if (/^(nguoi lap|ke toan)/.test(first)) break;
      const stt = num(g(r, 'stt'));
      if (stt) maxStt = Math.max(maxStt, stt);
      out.push({
        src, line: i + 1,
        so, key: invKey(so),
        ngay: date(g(r, 'ngay')),
        ten: txt(g(r, 'ten')),
        mst: mstNorm(g(r, 'mst')), root: mstRoot(g(r, 'mst')),
        ds: ds || 0, ts: txt(g(r, 'ts')), thue: thue || 0,
        tong: num(g(r, 'tong')),
        tt: txt(g(r, 'tt')), lq: txt(g(r, 'lq'))
      });
    }
    return { src, sheetName, rows: out, total, period, maxStt, tcvn3: isTcvn };
  }

  /* ---------- Đối chiếu ---------- */
  function compare(fa, fe, opt) {
    opt = Object.assign({ tol: 1 }, opt || {});
    const tol = opt.tol;
    const eq = (a, b) => Math.abs((a || 0) - (b || 0)) <= tol + 1e-9;
    const A = fa.rows.map((r, i) => Object.assign({}, r, { i, notes: [] }));
    const E = fe.rows.map((r, i) => Object.assign({}, r, { i, notes: [] }));
    const period = fa.period || fe.period || null;
    const inPeriod = d => !period || !d || (d >= period.from && d <= period.to);
    const usedA = new Set(), usedE = new Set();
    const pairs = [];
    const dayDiff = (a, b) => (a && b) ? Math.abs((Date.parse(a) - Date.parse(b)) / 864e5) : 999;

    function round(name, cond, score, unique) {
      const cands = [];
      const cntA = new Map(), cntE = new Map();
      for (const a of A) {
        if (usedA.has(a.i)) continue;
        for (const e of E) {
          if (usedE.has(e.i) || !cond(a, e)) continue;
          cands.push({ a, e, s: score(a, e) });
          cntA.set(a.i, (cntA.get(a.i) || 0) + 1);
          cntE.set(e.i, (cntE.get(e.i) || 0) + 1);
        }
      }
      cands.sort((x, y) => x.s - y.s || x.a.i - y.a.i || x.e.i - y.e.i);
      for (const c of cands) {
        if (usedA.has(c.a.i) || usedE.has(c.e.i)) continue;
        if (unique && (cntA.get(c.a.i) > 1 || cntE.get(c.e.i) > 1)) continue;
        usedA.add(c.a.i); usedE.add(c.e.i);
        pairs.push({ a: c.a, e: c.e, how: name, notes: [] });
      }
    }
    const money = (a, e) => Math.abs(a.ds - e.ds) + Math.abs(a.thue - e.thue);
    round('1. MST + Số HĐ', (a, e) => a.key && a.key === e.key && a.root && a.root === e.root,
      (a, e) => money(a, e) + (a.ngay === e.ngay ? 0 : 1e12));
    round('2. Số HĐ + Doanh số', (a, e) => a.key && a.key === e.key && eq(a.ds, e.ds),
      (a, e) => Math.abs(a.thue - e.thue) + dayDiff(a.ngay, e.ngay) * 1e6);
    round('3. MST + Doanh số + Thuế', (a, e) => a.root && a.root === e.root && eq(a.ds, e.ds) && eq(a.thue, e.thue) && (a.ds !== 0 || a.thue !== 0),
      (a, e) => dayDiff(a.ngay, e.ngay), true);
    round('4. Số HĐ + Ngày', (a, e) => a.key && a.key === e.key && a.ngay && a.ngay === e.ngay,
      (a, e) => money(a, e), true);

    // Chấm 5 tiêu chí
    for (const p of pairs) {
      const { a, e } = p;
      const mstExact = a.mst === e.mst, mstRootEq = a.root && a.root === e.root;
      p.c = [a.key === e.key, a.ngay === e.ngay, mstExact || mstRootEq, eq(a.ds, e.ds), eq(a.thue, e.thue)];
      if (!mstExact && mstRootEq) p.notes.push(`MST gốc khớp, mã chi nhánh ghi khác (${a.mst} / ${e.mst})`);
      if (p.how.startsWith('2')) p.notes.push('Cùng số HĐ và tiền nhưng MST khác: kiểm tra MST người bán' + (/^\d{12}$/.test(a.mst) ? ' (cá nhân AMISS dùng CCCD?)' : ''));
      if (p.how.startsWith('3')) p.notes.push('Cùng MST, cùng tiền nhưng số HĐ khác: kiểm tra nhập sai số HĐ');
      if (!p.c[1] && !inPeriod(e.ngay)) p.notes.push('Ngày EF ngoài kỳ ' + periodLabel(period));
      if (!p.c[1] && !inPeriod(a.ngay)) p.notes.push('Ngày AMISS ngoài kỳ ' + periodLabel(period));
      if (a.ds && e.ds && Math.sign(a.ds) !== Math.sign(e.ds)) p.notes.push('Doanh số ngược dấu');
      if (a.tt && !/moi$/.test(strip(a.tt))) p.notes.push('AMISS: ' + a.tt + (a.lq ? ' (' + a.lq.split('\n')[0] + ')' : ''));
    }

    const onlyA = A.filter(a => !usedA.has(a.i));
    const onlyE = E.filter(e => !usedE.has(e.i));

    // Giải thích lệch tiền: EF tách dòng / AMISS tách HĐ điều chỉnh
    const sumEq = (xs, target) => eq(xs.reduce((s, x) => s + x.ds, 0), target.ds) && eq(xs.reduce((s, x) => s + x.thue, 0), target.thue);
    for (const p of pairs) {
      if (p.c[3] && p.c[4]) continue;
      const { a, e } = p;
      // EF tách 1 HĐ thành nhiều dòng
      const splits = onlyE.filter(x => !x.role && x.root === e.root && x.key === e.key);
      if (splits.length && sumEq([e, ...splits], a)) {
        p.notes.push(`Giải thích: EF tách HĐ này thành ${splits.length + 1} dòng (${[e, ...splits].map(x => fmtNum(x.ds)).join(' + ')}), cộng lại khớp AMISS`);
        p.explained = true;
        splits.forEach(x => { x.role = 'split'; x.notes.push(`Dòng tách của HĐ ${e.so}, cộng với dòng đã ghép thì khớp AMISS`); });
        continue;
      }
      // AMISS tách HĐ điều chỉnh, EF gộp vào HĐ gốc
      const adjs = onlyA.filter(x => !x.role && x.root === a.root && x.i !== a.i);
      const pick = adjs.filter(x => /dieu chinh/.test(strip(x.tt))).concat(adjs.filter(x => !/dieu chinh/.test(strip(x.tt))));
      const hit = pick.find(x => sumEq([a, x], e));
      if (hit) {
        p.notes.push(`Giải thích: AMISS tách HĐ điều chỉnh số ${hit.so} (${fmtMoneyVN(hit.ds)}); EF ghi số sau điều chỉnh, cộng lại khớp`);
        p.explained = true;
        hit.role = 'merged';
        hit.notes.push(`Là HĐ điều chỉnh cho HĐ ${a.so}; EF đã gộp vào HĐ gốc`);
      }
    }
    const matchedE = new Set(pairs.map(p => p.e.root + '|' + p.e.key));
    for (const x of onlyE) {
      if (x.role !== 'split' && matchedE.has(x.root + '|' + x.key)) x.notes.unshift('Trùng số HĐ + MST với dòng EF khác đã khớp: có thể ghi 2 lần');
    }
    for (const x of [...onlyA, ...onlyE]) {
      if (!inPeriod(x.ngay)) x.notes.push('Ngày ngoài kỳ ' + periodLabel(period));
      if (x.ds === 0 && x.thue === 0) x.notes.push('HĐ giá trị 0');
      else if (x.ds < 0) x.notes.push('Doanh số âm (HĐ điều chỉnh giảm)');
      if (x.src === 'AMISS' && x.tt && !/moi$/.test(strip(x.tt)) && !x.role) x.notes.push('AMISS: ' + x.tt + (x.lq ? ' (' + x.lq.split('\n')[0] + ')' : ''));
    }
    // NCC chỉ xuất hiện ở một bên
    const rootsA = new Set(A.map(a => a.root)), rootsE = new Set(E.map(e => e.root));
    for (const x of onlyA) if (!x.role && !rootsE.has(x.root)) x.notes.push('NCC này không có HĐ nào bên EF');
    for (const x of onlyE) if (!x.role && !rootsA.has(x.root)) x.notes.push('NCC này không có HĐ nào bên AMISS');

    /* ---------- Gộp kết quả thành dòng báo cáo ---------- */
    const CRIT = ['Số HĐ', 'Ngày HĐ', 'MST', 'Doanh số', 'Thuế GTGT'];
    const lines = [];
    for (const p of pairs) {
      const bad = CRIT.filter((_, k) => !p.c[k]);
      lines.push({
        kind: bad.length ? 'lech' : 'khop',
        result: bad.length ? 'Lệch: ' + bad.join(', ') : 'Khớp đủ 5 tiêu chí',
        how: p.how, a: p.a, e: p.e, c: p.c, explained: !!p.explained,
        notes: p.notes
      });
    }
    for (const a of onlyA) lines.push({ kind: 'onlyA', result: a.role === 'merged' ? 'Chỉ có ở AMISS (đã gộp bên EF)' : 'Chỉ có ở AMISS', how: 'Không tìm thấy bên EF', a, e: null, notes: a.notes });
    for (const e of onlyE) lines.push({ kind: 'onlyE', result: e.role === 'split' ? 'Chỉ có ở EF (dòng tách)' : 'Chỉ có ở EF', how: 'Không tìm thấy bên AMISS', a: null, e, notes: e.notes });
    const d = l => (l.a || l.e).ngay || '9999';
    lines.sort((x, y) => d(x).localeCompare(d(y)) || ((x.a || x.e).key.padStart(20, '0')).localeCompare((y.a || y.e).key.padStart(20, '0')));
    lines.forEach(l => {
      l.dds = (l.a ? l.a.ds : 0) - (l.e ? l.e.ds : 0);
      l.dthue = (l.a ? l.a.thue : 0) - (l.e ? l.e.thue : 0);
    });

    /* ---------- Tổng hợp ---------- */
    const S = (arr, f) => arr.reduce((s, x) => s + f(x), 0);
    const grp = k => lines.filter(l => l.kind === k);
    const block = (label, ls) => ({
      label, nA: ls.filter(l => l.a).length, nE: ls.filter(l => l.e).length,
      dsA: S(ls, l => l.a ? l.a.ds : 0), dsE: S(ls, l => l.e ? l.e.ds : 0),
      thA: S(ls, l => l.a ? l.a.thue : 0), thE: S(ls, l => l.e ? l.e.thue : 0)
    });
    const balance = [
      block('1. Khớp đủ 5 tiêu chí', grp('khop')),
      block('2. Ghép được nhưng lệch ít nhất 1 tiêu chí', grp('lech')),
      block('3. Chỉ có ở AMISS', grp('onlyA')),
      block('4. Chỉ có ở EF', grp('onlyE')),
      block('TỔNG CỘNG các dòng chi tiết', lines)
    ];
    const crit = CRIT.map((name, k) => ({ name, ok: pairs.filter(p => p.c[k]).length, bad: pairs.filter(p => !p.c[k]).length }));
    const hows = {};
    pairs.forEach(p => { hows[p.how] = (hows[p.how] || 0) + 1; });

    // Cảnh báo về file nguồn
    const warns = [];
    const tot = balance[4];
    if (fa.total) {
      const dd = fa.total.ds - tot.dsA, dt = fa.total.thue - tot.thA;
      if (Math.abs(dd) > tol || Math.abs(dt) > tol) warns.push(`Dòng tổng in sẵn trong file AMISS ghi doanh số ${fmtNum(fa.total.ds)} và thuế ${fmtNum(fa.total.thue)}, chênh với tổng ${tot.nA} dòng chi tiết ${fmtMoneyVN(dd)} doanh số và ${fmtMoneyVN(dt)} thuế. File có thể đã bị lọc hoặc xóa bớt dòng.`);
    }
    if (fa.maxStt && fa.maxStt > fa.rows.length) warns.push(`Cột STT của AMISS chạy tới ${fa.maxStt} nhưng file chỉ có ${fa.rows.length} dòng: có thể file đã bị lọc trước khi xuất. Nên xuất lại bản đầy đủ.`);
    if (fe.total) {
      const dd = fe.total.ds - tot.dsE, dt = fe.total.thue - tot.thE;
      if (Math.abs(dd) > tol || Math.abs(dt) > tol) warns.push(`Dòng Cộng của file EF (${fmtNum(fe.total.ds)} / ${fmtNum(fe.total.thue)}) chênh với tổng ${tot.nE} dòng chi tiết ${fmtMoneyVN(dd)} doanh số, ${fmtMoneyVN(dt)} thuế.`);
    }
    if (fa.period && fe.period && (fa.period.from !== fe.period.from || fa.period.to !== fe.period.to))
      warns.push(`Hai file khác kỳ: AMISS ${periodLabel(fa.period)}, EF ${periodLabel(fe.period)}.`);

    // Theo nhà cung cấp
    const ncc = new Map();
    const addN = (r, side) => {
      const k = r.root || ('(trống) ' + r.ten);
      let o = ncc.get(k);
      if (!o) { o = { mst: r.root, tenA: '', tenE: '', nA: 0, nE: 0, dsA: 0, dsE: 0, thA: 0, thE: 0 }; ncc.set(k, o); }
      if (side === 'A') { o.nA++; o.dsA += r.ds; o.thA += r.thue; o.tenA = o.tenA || r.ten; }
      else { o.nE++; o.dsE += r.ds; o.thE += r.thue; o.tenE = o.tenE || r.ten; }
    };
    A.forEach(r => addN(r, 'A')); E.forEach(r => addN(r, 'E'));
    const suppliers = [...ncc.values()].map(o => Object.assign(o, { ten: o.tenA || o.tenE, dds: o.dsA - o.dsE, dth: o.thA - o.thE }))
      .sort((x, y) => Math.abs(y.dds) - Math.abs(x.dds) || Math.abs(y.dth) - Math.abs(x.dth) || x.ten.localeCompare(y.ten));

    return { lines, balance, crit, hows, warns, suppliers, period, tol, nPairs: pairs.length, fa, fe };
  }

  function periodLabel(p) {
    if (!p) return '';
    if (p.from.slice(0, 7) === p.to.slice(0, 7) && p.from.endsWith('-01')) return 'T' + Number(p.from.slice(5, 7)) + '/' + p.from.slice(0, 4);
    return fmtDate(p.from) + ' – ' + fmtDate(p.to);
  }

  /* ---------- Xuất Excel ---------- */
  function buildWorkbook(XLSX, R) {
    const wb = XLSX.utils.book_new();
    const font = { name: 'Arial', sz: 10 };
    const B = { style: 'thin', color: { rgb: 'BFBFBF' } };
    const border = { top: B, bottom: B, left: B, right: B };
    const head = { font: Object.assign({}, font, { bold: true, color: { rgb: 'FFFFFF' } }), fill: { fgColor: { rgb: '0D7680' } }, alignment: { wrapText: true, vertical: 'center', horizontal: 'center' }, border };
    const st = {
      base: { font, border },
      num: { font, border, numFmt: '#,##0;[Red]-#,##0' },
      date: { font, border, numFmt: 'dd/mm/yyyy' },
      ok: { font: Object.assign({}, font, { color: { rgb: '1E7B34' } }), border, alignment: { horizontal: 'center' } },
      bad: { font: Object.assign({}, font, { bold: true, color: { rgb: '9C0006' } }), fill: { fgColor: { rgb: 'FFC7CE' } }, border, alignment: { horizontal: 'center' } },
      na: { font: Object.assign({}, font, { color: { rgb: '808080' } }), border, alignment: { horizontal: 'center' } },
      title: { font: { name: 'Arial', sz: 14, bold: true, color: { rgb: '990F3D' } } },
      sec: { font: Object.assign({}, font, { bold: true, color: { rgb: 'FFFFFF' } }), fill: { fgColor: { rgb: '1A1817' } }, border },
      bold: { font: Object.assign({}, font, { bold: true }), border },
      boldNum: { font: Object.assign({}, font, { bold: true }), border, numFmt: '#,##0;[Red]-#,##0' },
      warn: { font: Object.assign({}, font, { color: { rgb: '9C0006' } }), alignment: { wrapText: true, vertical: 'top' } },
      note: { font, alignment: { wrapText: true, vertical: 'top' } },
      rowBad: { font: Object.assign({}, font, { bold: true, color: { rgb: '9C0006' } }), border },
      rowOnly: { font: Object.assign({}, font, { bold: true, color: { rgb: '7F6000' } }), fill: { fgColor: { rgb: 'FFF2CC' } }, border },
      rowOk: { font: Object.assign({}, font, { color: { rgb: '1E7B34' } }), border }
    };
    const serial = ymd => ymd ? (Date.UTC(+ymd.slice(0, 4), +ymd.slice(5, 7) - 1, +ymd.slice(8, 10)) - Date.UTC(1899, 11, 30)) / 864e5 : null;
    const cell = (v, s) => {
      if (v == null || v === '') return { t: 's', v: '', s: s || st.base };
      if (typeof v === 'number') return { t: 'n', v, s: s || st.num };
      return { t: 's', v: String(v), s: s || st.base };
    };
    const dcell = ymd => ymd ? { t: 'n', v: serial(ymd), s: st.date } : cell('', st.base);
    const sheet = (rows, cols, extra) => {
      const ws = XLSX.utils.aoa_to_sheet([[]]);
      rows.forEach((r, i) => r.forEach((c, j) => { if (c) ws[XLSX.utils.encode_cell({ r: i, c: j })] = c; }));
      ws['!ref'] = XLSX.utils.encode_range({ s: { r: 0, c: 0 }, e: { r: Math.max(rows.length - 1, 0), c: Math.max(cols.length - 1, 0) } });
      ws['!cols'] = cols.map(w => ({ wch: w }));
      return Object.assign(ws, extra || {});
    };

    const P = periodLabel(R.period) || '';
    // Sheet Tổng hợp
    const T = [];
    T.push([cell(`ĐỐI CHIẾU HÓA ĐƠN ĐẦU VÀO ${P}: AMISS (bảng kê HĐĐT) và EF (phần mềm kế toán)`, st.title)]);
    T.push([cell(`Tiêu chí: ① Số HĐ ② Ngày HĐ ③ MST ④ Doanh số chưa thuế ⑤ Thuế GTGT. Dung sai tiền ±${R.tol}đ. Chênh lệch = AMISS − EF. File: ${R.fa.fileName || ''} | ${R.fe.fileName || ''}`, st.note)]);
    T.push([]);
    T.push(['A. CÂN ĐỐI TỔNG', 'Số HĐ AMISS', 'Số HĐ EF', 'Doanh số AMISS', 'Doanh số EF', 'Chênh doanh số', 'Thuế AMISS', 'Thuế EF', 'Chênh thuế'].map(x => cell(x, head)));
    R.balance.forEach((b, i) => {
      const s = i === 4 ? st.boldNum : st.num;
      T.push([cell(b.label, i === 4 ? st.bold : st.base), cell(b.nA, s), cell(b.nE, s), cell(b.dsA, s), cell(b.dsE, s), cell(b.dsA - b.dsE, s), cell(b.thA, s), cell(b.thE, s), cell(b.thA - b.thE, s)]);
    });
    R.warns.forEach(w => T.push([cell('⚠ ' + w, st.warn)]));
    T.push([]);
    T.push([cell(`B. KẾT QUẢ THEO TỪNG TIÊU CHÍ (trên ${R.nPairs} cặp HĐ ghép được)`, head), cell('Khớp', head), cell('Lệch', head)]);
    const circ = ['①', '②', '③', '④', '⑤'];
    R.crit.forEach((c, i) => T.push([cell(circ[i] + ' ' + c.name), cell(c.ok), cell(c.bad, c.bad ? st.bad : st.num)]));
    T.push([]);
    T.push([cell('C. CÁCH GHÉP HÓA ĐƠN', head), cell('Số cặp', head)]);
    Object.keys(R.hows).sort().forEach(k => T.push([cell(k), cell(R.hows[k])]));
    T.push([]);
    T.push([cell('D. NGUYÊN TẮC ĐỐI CHIẾU', st.sec)]);
    [
      `• Dung sai tiền ±${R.tol}đ (do làm tròn). Lệch lớn hơn tính là Lệch.`,
      '• Số HĐ so sánh sau khi bỏ số 0 đầu (00000068 = 68). Không có ký hiệu HĐ nên 2 HĐ trùng số của 2 NCC khác nhau được phân biệt bằng MST.',
      '• MST: chỉ khác mã chi nhánh (VD 0100111289-008 và 0100111289-00) tính là Khớp, có ghi chú.',
      '• Ghép theo thứ tự ưu tiên: (1) MST + Số HĐ; (2) Số HĐ + Doanh số khi MST khác; (3) MST + Doanh số + Thuế khi số HĐ khác, chỉ khi duy nhất; (4) Số HĐ + Ngày, chỉ khi duy nhất.',
      '• Tên EF được chuyển từ font TCVN3 sang Unicode; tên chỉ để tham khảo, không dùng để chấm khớp.'
    ].forEach(x => T.push([cell(x, st.note)]));
    const wsT = sheet(T, [46, 14, 14, 18, 18, 18, 16, 16, 16]);
    wsT['!merges'] = T.map((r, i) => (r.length === 1 && r[0] && r[0].v) ? { s: { r: i, c: 0 }, e: { r: i, c: 8 } } : null).filter(Boolean);
    wsT['!rows'] = T.map(r => (r.length === 1 && r[0] && r[0].s === st.warn) ? { hpt: 30 } : null);
    XLSX.utils.book_append_sheet(wb, wsT, 'Tổng hợp');

    // Sheet chi tiết
    const H = ['Kết quả', 'Cách ghép', 'AMISS - Số HĐ', 'AMISS - Ngày', 'AMISS - Tên người bán', 'AMISS - MST', 'AMISS - Doanh số', 'AMISS - Thuế suất', 'AMISS - Thuế GTGT', 'AMISS - Trạng thái',
      'EF - Số HĐ', 'EF - Ngày', 'EF - Tên', 'EF - MST', 'EF - Doanh số', 'EF - Thuế suất', 'EF - Thuế GTGT',
      '① Số HĐ', '② Ngày HĐ', '③ MST', '④ Doanh số', '⑤ Thuế GTGT', 'Chênh doanh số (AMISS − EF)', 'Chênh thuế (AMISS − EF)', 'Ghi chú'];
    const W = [26, 22, 12, 11, 36, 15, 14, 9, 13, 18, 12, 11, 36, 15, 14, 9, 13, 9, 9, 9, 9, 9, 15, 14, 60];
    const detail = ls => {
      const rows = [H.map(x => cell(x, head))];
      ls.forEach(l => {
        const a = l.a || {}, e = l.e || {};
        const rs = l.kind === 'khop' ? st.rowOk : l.kind === 'lech' ? st.rowBad : st.rowOnly;
        const crit = l.c ? l.c.map(ok => cell(ok ? 'Khớp' : 'Lệch', ok ? st.ok : st.bad)) : [0, 1, 2, 3, 4].map(() => cell('—', st.na));
        rows.push([cell(l.result, rs), cell(l.how),
          cell(a.so), dcell(a.ngay), cell(a.ten), cell(a.mst), cell(l.a ? a.ds : ''), cell(a.ts), cell(l.a ? a.thue : ''), cell(a.tt),
          cell(e.so), dcell(e.ngay), cell(e.ten), cell(e.mst), cell(l.e ? e.ds : ''), cell(e.ts), cell(l.e ? e.thue : ''),
          ...crit, cell(l.dds), cell(l.dthue), cell(l.notes.join('; '))]);
      });
      const n = rows.length;
      const S = (k, f) => ls.reduce((s, l) => s + (l[k] ? f(l[k]) : 0), 0);
      const tot = Array(25).fill(null).map(() => cell('', st.bold));
      tot[0] = cell('TỔNG', st.bold);
      tot[6] = cell(S('a', x => x.ds), st.boldNum); tot[8] = cell(S('a', x => x.thue), st.boldNum);
      tot[14] = cell(S('e', x => x.ds), st.boldNum); tot[16] = cell(S('e', x => x.thue), st.boldNum);
      tot[22] = cell(ls.reduce((s, l) => s + l.dds, 0), st.boldNum); tot[23] = cell(ls.reduce((s, l) => s + l.dthue, 0), st.boldNum);
      rows.push(tot);
      return sheet(rows, W, { '!autofilter': { ref: XLSX.utils.encode_range({ s: { r: 0, c: 0 }, e: { r: n - 1, c: 24 } }) }, '!rows': [{ hpt: 32 }] });
    };
    XLSX.utils.book_append_sheet(wb, detail(R.lines), 'Đối chiếu chi tiết');
    XLSX.utils.book_append_sheet(wb, detail(R.lines.filter(l => l.kind === 'lech')), 'Lệch tiêu chí');
    XLSX.utils.book_append_sheet(wb, detail(R.lines.filter(l => l.kind === 'onlyA')), 'Chỉ có ở AMISS');
    XLSX.utils.book_append_sheet(wb, detail(R.lines.filter(l => l.kind === 'onlyE')), 'Chỉ có ở EF');

    const NH = ['MST (gốc)', 'Tên NCC (AMISS, nếu không có lấy EF)', 'Số HĐ AMISS', 'Số HĐ EF', 'Doanh số AMISS', 'Doanh số EF', 'Chênh doanh số', 'Thuế AMISS', 'Thuế EF', 'Chênh thuế'];
    const N = [NH.map(x => cell(x, head))];
    R.suppliers.forEach(o => N.push([cell(o.mst), cell(o.ten), cell(o.nA), cell(o.nE), cell(o.dsA), cell(o.dsE), cell(o.dds, Math.abs(o.dds) > R.tol ? Object.assign({}, st.num, { font: Object.assign({}, font, { bold: true, color: { rgb: '9C0006' } }) }) : st.num), cell(o.thA), cell(o.thE), cell(o.dth)]));
    XLSX.utils.book_append_sheet(wb, sheet(N, [16, 50, 11, 10, 16, 16, 16, 14, 14, 14], { '!autofilter': { ref: XLSX.utils.encode_range({ s: { r: 0, c: 0 }, e: { r: N.length - 1, c: 9 } }) } }), 'Theo nhà cung cấp');
    return wb;
  }

  const api = { readFile, compare, buildWorkbook, tcvn3, periodLabel, fmtDate, fmtNum, fmtMoneyVN };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  else root.DoiChieu = api;
})(typeof window !== 'undefined' ? window : globalThis);
