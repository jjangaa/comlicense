// Copyright (c) Zzang_AA. All rights reserved.
// 엑셀 파일(.xlsx·.xlsm)을 이 기기 안에서 읽어 채점한다. 파일은 어디로도 보내지 않는다.
// 문제와 기준은 exams.js, 정답값은 answers.js에 있다.
(function (root) {
  // ── 압축 풀기
  async function unzip(buf) {
    const b = new Uint8Array(buf), v = new DataView(b.buffer, b.byteOffset, b.byteLength), td = new TextDecoder();
    let e = b.length - 22;
    while (e >= 0 && v.getUint32(e, true) !== 0x06054b50) e--;
    if (e < 0) throw new Error('엑셀 파일(.xlsx, .xlsm)이 아니거나 파일이 손상되었어요.');
    const out = {}, jobs = []; let p = v.getUint32(e + 16, true);
    for (let i = v.getUint16(e + 10, true); i > 0 && v.getUint32(p, true) === 0x02014b50; i--) {
      const m = v.getUint16(p + 10, true), size = v.getUint32(p + 20, true), n = v.getUint16(p + 28, true), at = v.getUint32(p + 42, true);
      const name = td.decode(b.subarray(p + 46, p + 46 + n)).replace(/^\//, '');
      p += 46 + n + v.getUint16(p + 30, true) + v.getUint16(p + 32, true);
      const s = at + 30 + v.getUint16(at + 26, true) + v.getUint16(at + 28, true), raw = b.subarray(s, s + size);
      if (!/\.(xml|rels|vml)$/i.test(name)) { out[name] = raw; continue; }
      jobs.push((async () => { out[name] = td.decode(m === 8 ? await new Response(new Blob([raw]).stream().pipeThrough(new DecompressionStream('deflate-raw'))).arrayBuffer() : raw); })());
    }
    await Promise.all(jobs); return out;
  }

  // ── XML 읽기 도우미
  const dec = (s) => String(s ?? '').replace(/&#(x?)([0-9a-f]+);/gi, (_, x, n) => String.fromCodePoint(parseInt(n, x ? 16 : 10))).replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, '&');
  const attr = (tag, n) => { const m = String(tag).match(new RegExp(`(?:^|\\s)${n}="([^"]*)"`)); return m ? dec(m[1]) : undefined; };
  const all = (x, n) => [...String(x || '').matchAll(new RegExp(`<${n}(\\s[^>]*?)?(?:/>|>([\\s\\S]*?)</${n}>)`, 'g'))].map((m) => ({ a: m[1] || '', x: m[2] || '', all: m[0] }));
  const one = (x, n) => all(x, n)[0];
  const val = (x, n) => { const t = one(x, n); return t && attr(t.a, 'val'); };
  const texts = (x) => all(x, 't').map((t) => dec(t.x)).join('');
  const colN = (s) => [...s].reduce((n, c) => n * 26 + c.charCodeAt(0) - 64, 0);
  const colS = (n) => { let s = ''; for (; n; n = (n - 1) / 26 | 0) s = String.fromCharCode(65 + (n - 1) % 26) + s; return s; };
  const box = (r) => { const m = r.replace(/\$/g, '').match(/^([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?$/); return { c1: colN(m[1]), r1: +m[2], c2: colN(m[3] || m[1]), r2: +(m[4] || m[2]) }; };
  const cellsOf = (r) => { const b = box(r), o = []; for (let y = b.r1; y <= b.r2; y++) for (let x = b.c1; x <= b.c2; x++) o.push(colS(x) + y); return o; };
  const join = (base, t) => { if (t[0] === '/') return t.slice(1); const p = base.split('/').slice(0, -1); for (const s of t.split('/')) s === '..' ? p.pop() : s !== '.' && p.push(s); return p.join('/'); };
  const rels = (z, f) => { const p = f.split('/'), n = p.pop(); return all(z[[...p, '_rels', n + '.rels'].join('/')], 'Relationship').map((r) => ({ id: attr(r.a, 'Id'), type: (attr(r.a, 'Type') || '').split('/').pop(), to: attr(r.a, 'TargetMode') === 'External' ? '' : join(f, attr(r.a, 'Target') || '') })); };
  const rgb = (t) => { const c = t && attr(t.a, 'rgb'); return c ? c.slice(-6).toUpperCase() : null; };

  const FMT = { 1: '0', 2: '0.00', 3: '#,##0', 4: '#,##0.00', 14: 'yyyy-mm-dd', 31: 'yyyy"년" mm"월" dd"일"', 41: '_-* #,##0_-;-* #,##0_-;_-* "-"_-;_-@_-', 42: '_-"₩"* #,##0_-;-"₩"* #,##0_-;_-"₩"* "-"_-;_-@_-', 5: '"₩"#,##0', 6: '"₩"#,##0;[Red]\\-"₩"#,##0', 49: '@' };
  // 엑셀이 저장하며 덧붙이는 글자를 뺀 표시 형식. "박스"와 박스는 같은 것으로 본다
  const normFmt = (f) => String(f || '').replace(/\[\$(₩)?[^\]]*\]/g, '$1').replace(/;@$/, '').replace(/_./g, '').replace(/["\\\s]/g, '').toLowerCase();
  const normF = (f) => String(f || '').replace(/_xlfn\.(_xlws\.)?/g, '').replace(/"[^"]*"|\s+/g, (m) => (m[0] === '"' ? m : '')).toUpperCase().replace(/^=/, '');

  function readStyles(x) {
    const nf = Object.fromEntries(all((one(x, 'numFmts') || {}).x, 'numFmt').map((t) => [attr(t.a, 'numFmtId'), attr(t.a, 'formatCode')]));
    const on = (t) => !!t && !['0', 'false', 'none'].includes(attr(t.a, 'val'));
    const font = (t) => ({ name: val(t.x, 'name'), size: +val(t.x, 'sz'), bold: on(one(t.x, 'b')), italic: on(one(t.x, 'i')), u: one(t.x, 'u') ? val(t.x, 'u') || 'single' : null, color: rgb(one(t.x, 'color')) });
    const fonts = all((one(x, 'fonts') || {}).x, 'font').map(font);
    const fills = all((one(x, 'fills') || {}).x, 'fill').map((t) => { const p = one(t.x, 'patternFill'); return p && attr(p.a, 'patternType') === 'solid' ? rgb(one(p.x, 'fgColor')) : null; });
    const borders = all((one(x, 'borders') || {}).x, 'border').map((t) => Object.fromEntries(['left', 'right', 'top', 'bottom'].map((s) => { const e = one(t.x, s); return [s, (e && attr(e.a, 'style')) || null]; })));
    const xf = all((one(x, 'cellXfs') || {}).x, 'xf').map((t) => ({ fmt: nf[attr(t.a, 'numFmtId')] ?? FMT[attr(t.a, 'numFmtId')] ?? 'General', font: fonts[+attr(t.a, 'fontId')] || {}, fill: fills[+attr(t.a, 'fillId')] || null, border: borders[+attr(t.a, 'borderId')] || {}, h: attr((one(t.x, 'alignment') || {}).a, 'horizontal') }));
    const dxf = all((one(x, 'dxfs') || {}).x, 'dxf').map((t) => { const f = one(t.x, 'font'), p = one(t.x, 'patternFill'); return { bold: f ? on(one(f.x, 'b')) : false, color: f ? rgb(one(f.x, 'color')) : null, fill: p ? rgb(one(p.x, 'bgColor')) || rgb(one(p.x, 'fgColor')) : null }; });
    return { xf, dxf };
  }

  async function readBook(buf) {
    const z = await unzip(buf), wx = z['xl/workbook.xml'];
    if (!wx) throw new Error('엑셀 통합 문서의 내용을 찾지 못했어요.');
    const ss = all(z['xl/sharedStrings.xml'], 'si').map((t) => texts(t.x.replace(/<rPh[\s\S]*?<\/rPh>/g, '')));
    const st = readStyles(z['xl/styles.xml'] || ''), R = Object.fromEntries(rels(z, 'xl/workbook.xml').map((r) => [r.id, r.to]));
    const sheets = {}, order = [];
    for (const s of all(wx, 'sheet')) {
      const f = R[attr(s.a, 'r:id')], x = z[f] || '', name = attr(s.a, 'name'), cells = {}, shared = {}, rows = {};
      for (const r of all((one(x, 'sheetData') || {}).x, 'row')) {
        rows[+attr(r.a, 'r')] = { ht: +attr(r.a, 'ht') || null, hidden: attr(r.a, 'hidden') === '1' };
        for (const c of all(r.x, 'c')) {
          const ref = attr(c.a, 'r'), t = attr(c.a, 't'), fx = one(c.x, 'f'), vx = one(c.x, 'v'); let v = vx ? dec(vx.x) : '';
          if (t === 's') v = ss[+v] ?? ''; else if (t === 'inlineStr') v = texts(c.x); else if (vx && t !== 'str' && t !== 'e' && t !== 'b') v = Number(v);
          let form = null;
          if (fx) { const si = attr(fx.a, 'si'); form = dec(fx.x); if (si !== undefined) { if (form) shared[si] = form; else form = shared[si] || ''; } }
          cells[ref] = { v, f: form, s: st.xf[+attr(c.a, 's') || 0] || {} };
        }
      }
      const rel = rels(z, f), of = (t) => rel.filter((r) => r.type === t).map((r) => r.to), dr = of('drawing')[0];
      sheets[name] = { name, x, cells, rows, dr: z[dr] || '', vml: of('vmlDrawing').map((n) => z[n] || '').join(''), notes: of('comments').map((n) => z[n] || '').join(''),
        charts: dr ? rels(z, dr).filter((r) => r.type === 'chart').map((r) => z[r.to] || '') : [],
        pivots: of('pivotTable').map((n) => ({ x: z[n] || '', cache: z[(rels(z, n).find((r) => r.type === 'pivotCacheDefinition') || {}).to] || '' })) };
      order.push(name);
    }
    return { sheets, order, vba: !!z['xl/vbaProject.bin'], dxf: st.dxf };
  }

  // ── 비교 도우미
  const V = (s, r) => (s.cells[r] ? s.cells[r].v : ''), S = (s, r) => (s.cells[r] && s.cells[r].s) || {};
  const near = (a, b) => typeof a === 'number' && typeof b === 'number' ? Math.abs(a - b) <= Math.max(1e-6, Math.abs(b) * 1e-6) : String(a) === String(b);
  const same = (a, b) => (b === '' ? a === '' : a !== '' && near(typeof b === 'number' && typeof a === 'string' && a.trim() !== '' ? NaN : a, b));
  const show = (v) => (v === '' || v == null ? '(빈 셀)' : typeof v === 'number' ? String(+v.toPrecision(12)) : String(v));
  const res = (ok, user, ans) => ({ ok, user, ans });
  const every = (s, r, fn, user, ans) => { const bad = cellsOf(r).find((c) => !fn(S(s, c), c)); return res(!bad, bad ? `${bad}: ${user(S(s, bad), bad)}` : '맞음', ans); };
  const needFns = (f, fns) => { const n = normF(f).replace(/"[^"]*"/g, ''); return fns.filter((k) => !new RegExp(`(^|[^A-Z0-9.])${k.replace('.', '\\.')}\\(`).test(n)); };

  const CK = {
    merge(s, q) {
      const c = S(s, q.r.split(':')[0]), f = c.font || {}, m = all(s.x, 'mergeCell').some((t) => attr(t.a, 'ref') === q.r), bad = [];
      if (!m) bad.push('병합 안 됨'); if (c.h !== 'center') bad.push('가운데 맞춤 아님');
      if (f.name !== q.font) bad.push('글꼴 ' + (f.name || '기본')); if (f.size !== q.size) bad.push('크기 ' + f.size); if (!!f.bold !== !!q.bold) bad.push('굵게 아님'); if (q.u && f.u !== q.u) bad.push('이중 밑줄 아님');
      return res(!bad.length, bad.join(', ') || '맞음', `병합, 가운데 맞춤, ${q.font} ${q.size}, 굵게${q.u ? ', 이중 실선 밑줄' : ''}`);
    },
    fmt: (s, q) => every(s, q.r, (c) => { const n = normFmt(c.fmt); return n === normFmt(q.f) || n.split(';')[0] === normFmt(q.f) && !/@/.test(q.f); }, (c) => c.fmt || '일반', q.f),
    zero: (s, q) => every(s, q.r, (c) => { const p = normFmt(c.fmt).replace(/\*/g, '').split(';'); return p[0] === '#,##0' && p[2] === '-'; }, (c) => c.fmt || '일반', q.f),
    won: (s, q) => every(s, q.r, (c) => /^[₩]\*?#,##0$/.test(normFmt(c.fmt).split(';')[0]), (c) => c.fmt || '일반', '통화(₩), 소수 0자리'),
    fill: (s, q) => every(s, q.r, (c) => c.fill === q.c && (!q.center || c.h === 'center'), (c) => (c.fill === q.c ? '가운데 맞춤 아님' : '채우기 색 ' + (c.fill || '없음')), `채우기 색 ${q.c}${q.center ? ', 가운데 맞춤' : ''}`),
    center: (s, q) => every(s, q.r, (c) => c.h === 'center', () => '가운데 맞춤 아님', '가운데 맞춤'),
    bi: (s, q) => every(s, q.r, (c) => c.font && c.font.bold && c.font.italic, () => '굵은 기울임꼴 아님', '굵은 기울임꼴'),
    noborder: (s, q) => every(s, q.r, (c) => !c.border || !Object.values(c.border).some(Boolean), () => '테두리가 남아 있음', '테두리 없음'),
    // 안쪽 선은 두 셀 가운데 어느 쪽에 저장되어도 인정한다
    border(s, q) {
      const b = box(q.r), at = (x, y) => (S(s, colS(x) + y).border || {}), thick = ['medium', 'thick'];
      for (let y = b.r1; y <= b.r2; y++) for (let x = b.c1; x <= b.c2; x++) for (const [d, dx, dy, o] of [['left', -1, 0, 'right'], ['right', 1, 0, 'left'], ['top', 0, -1, 'bottom'], ['bottom', 0, 1, 'top']]) {
        const edge = d === 'left' ? x === b.c1 : d === 'right' ? x === b.c2 : d === 'top' ? y === b.r1 : y === b.r2;
        const L = at(x, y)[d] || (x + dx > 0 && y + dy > 0 && at(x + dx, y + dy)[o]);
        if (edge ? !thick.includes(L) : !L) return res(false, `${colS(x)}${y}: ${edge ? '바깥쪽이 굵은 테두리가 아님' : '안쪽 테두리 없음'}`, '모든 테두리 + 굵은 바깥쪽 테두리');
      }
      return res(true, '맞음', '모든 테두리 + 굵은 바깥쪽 테두리');
    },
    bottom(s, q) {
      const b = box(q.r), bad = cellsOf(q.r).find((c) => !['medium', 'thick'].includes((S(s, c).border || {}).bottom) && !['medium', 'thick'].includes((S(s, c.replace(/\d+/, b.r2 + 1)).border || {}).top));
      return res(!bad, bad ? `${bad}: 굵은 아래쪽 테두리 없음` : '맞음', '굵은 아래쪽 테두리');
    },
    note(s, q) {
      const t = all(s.notes, 'comment').find((c) => attr(c.a, 'ref') === q.r), ok = t && texts(t.x).replace(/^[^\n]*:\n/, '').trim() === q.v, b = box(q.r);
      const vis = all(s.vml, 'x:ClientData').some((c) => /<x:Visible/.test(c.x) && +(c.x.match(/<x:Row>(\d+)/) || [])[1] === b.r1 - 1 && +(c.x.match(/<x:Column>(\d+)/) || [])[1] === b.c1 - 1);
      return res(!!(ok && vis), !t ? '메모 없음' : !ok ? '메모 내용이 다름' : vis ? '맞음' : '항상 표시가 아님', `메모 "${q.v}", 항상 표시`);
    },
    width(s, q) { const n = colN(q.col), t = all(s.x, 'col').find((c) => +attr(c.a, 'min') <= n && +attr(c.a, 'max') >= n), w = t ? +attr(t.a, 'width') : 0; return res(w >= q.v && w < q.v + 1, w ? '너비 약 ' + w.toFixed(1) : '기본 너비', '너비 ' + q.v); },
    height(s, q) { for (let r = q.from; r <= q.to; r++) { const h = s.rows[r] && s.rows[r].ht; if (!h || Math.abs(h - q.v) > .8) return res(false, `${r}행: ${h || '기본'} 높이`, '높이 ' + q.v); } return res(true, '맞음', '높이 ' + q.v); },
    tab(s, q) { const c = rgb(one(s.x, 'tabColor')); return res(c === q.c, c ? '탭 색 ' + c : '탭 색 없음', '표준 색-파랑'); },
    protect(s) { const t = one(s.x, 'sheetProtection'), ok = t && attr(t.a, 'sheet') === '1'; return res(!!ok, ok ? '맞음' : '보호 안 됨', '시트 보호'); },
    sort(s, q, A) {
      const b = box(q.r), rowsOf = (get) => { const o = []; for (let y = b.r1 + 1; y <= b.r2; y++) { const r = []; for (let x = b.c1; x <= b.c2; x++) r.push(show(get(colS(x) + y))); o.push(r.join('|')); } return o; };
      const mine = rowsOf((c) => V(s, c)), key = []; for (let y = b.r1 + 1; y <= b.r2; y++) key.push(String(V(s, q.by + y)));
      const asc = key.every((k, i) => k && (!i || key[i - 1].localeCompare(k, 'ko') <= 0)), whole = [...mine].sort().join('\n') === [...A.rows].sort().join('\n');
      return res(asc && whole, !asc ? '순서가 다름' : whole ? '맞음' : '행의 내용이 섞이거나 바뀜', '권역 오름차순');
    },
    cf(s, q, A, wb) {
      const L = all(s.x, 'conditionalFormatting').flatMap((t) => all(t.x, 'cfRule').map((r) => ({ r: attr(t.a, 'sqref'), t: attr(r.a, 'type'), f: dec((one(r.x, 'formula') || {}).x), d: wb.dxf[+attr(r.a, 'dxfId')] || {} }))), ans = '=' + q.f[0];
      if (L.length !== 1) return res(false, L.length ? `규칙이 ${L.length}개` : '조건부 서식 없음', ans);
      const c = L[0], bad = [];
      if (c.r !== q.r) bad.push('범위 ' + c.r); if (c.t !== 'expression' || !q.f.some((f) => normF(f) === normF(c.f))) bad.push('수식 =' + c.f);
      if (q.bold && !c.d.bold) bad.push('굵게 아님'); if (q.color && !q.color.includes(c.d.color)) bad.push('글꼴 색이 다름'); if (q.fill && c.d.fill !== q.fill) bad.push('채우기 색이 다름');
      return res(!bad.length, bad.join(', ') || '맞음', ans);
    },
    adv(s, q, A) { const o = box(q.out), bad = A.rows.flatMap((r, i) => r.map((v, j) => [colS(o.c1 + j) + (o.r1 + i), v])).find(([c, v]) => !same(V(s, c), v)), more = V(s, colS(o.c1) + (o.r1 + A.rows.length)) !== ''; return res(!bad && !more, bad ? `${bad[0]}: ${show(V(s, bad[0]))}` : more ? '추출된 행이 더 많음' : '맞음', `${A.rows.length - 1}개 행 추출`); },
    filter(s, q, A) {
      const f = one(s.x, 'autoFilter'), b = box(q.r); if (!f || attr(f.a, 'ref') !== q.r) return res(false, f ? '필터 범위 ' + attr(f.a, 'ref') : '자동 필터 없음', q.r);
      const col = (i) => all(f.x, 'filterColumn').find((c) => +attr(c.a, 'colId') === i), t = one((col(q.top[0]) || {}).x, 'top10'), vis = []; for (let y = b.r1 + 1; y <= b.r2; y++) if (!(s.rows[y] || {}).hidden) vis.push(y);
      const top = t && attr(t.a, 'percent') === '1' && +attr(t.a, 'val') === q.top[1] && attr(t.a, 'top') !== '0', cat = col(q.eq[0]), ok = vis.join() === A.vis.join();
      return res(!!(top && cat && ok), !cat ? '강좌분류 조건 없음' : !top ? '상위 30% 조건 없음' : ok ? '맞음' : `${vis.length}개 행이 보임`, `어학, 상위 30%: ${A.vis.length}개 행`);
    },
    calc(s, q, A) {
      for (const [i, c] of cellsOf(q.r).entries()) {
        const x = s.cells[c], v = V(s, c);
        if (!x || x.f == null) return res(false, `${c}: ${v === '' ? '수식 없음' : `값만 입력됨(${show(v)})`}`, q.a);
        const miss = needFns(x.f, q.fn || []); if (miss.length) return res(false, `${c}: =${x.f} (${miss.join(', ')} 없음)`, q.a);
        if (q.between ? !(Number.isInteger(v) && v >= q.between[0] && v <= q.between[1]) || normF(x.f).includes('"') : !same(v, A[i])) return res(false, `${c}: 결과 ${show(v)}${q.between ? '' : ` (정답 ${show(A[i])})`}`, q.a);
      }
      return res(true, '맞음', q.a);
    },
    goal(s, q) { const a = V(s, q.cell), b = V(s, q.target), ok = typeof a === 'number' && Math.abs(a - q.by) <= Math.abs(q.by) * 1e-4 && typeof b === 'number' && Math.abs(b - q.to) <= q.to * 1e-4 && s.cells[q.cell].f == null && s.cells[q.target].f != null; return res(ok, `${q.cell}=${show(a)}, ${q.target}=${show(b)}`, `${q.cell}=${q.by.toLocaleString()}, ${q.target}=${q.to.toLocaleString()}`); },
    // 품목 순서는 통합 방법에 따라 달라질 수 있어 이름으로 찾아 비교한다
    consol(s, q, A) {
      const b = box(q.r), key = (r) => String(V(s, colS(b.c1) + r)), head = (c) => String(V(s, colS(c) + b.r1));
      for (const [name, col, want] of A) { let r = 0, c = 0; for (let y = b.r1 + 1; y <= b.r2; y++) if (key(y) === name) r = y; for (let x = b.c1 + 1; x <= b.c2; x++) if (head(x) === col) c = x; const v = r && c ? V(s, colS(c) + r) : ''; if (!same(v, want)) return res(false, `${name} ${col}: ${show(v)}`, show(want)); }
      return res(true, '맞음', '통합 완료');
    },
    subtotal(s, q, A) {
      const b = box(q.r), L = [], keys = []; for (let y = b.r1 + 1; y <= b.r2 + 20; y++) { const f = ['D', 'E'].map((c) => [c, s.cells[c + y]]).filter(([, c]) => c && c.f != null && /SUBTOTAL\(/i.test(c.f)); if (f.length) f.forEach(([c, x]) => L.push([c, +(x.f.match(/SUBTOTAL\((\d+)/i) || [])[1] % 100, x.v])); else if (V(s, 'A' + y) !== '') keys.push(String(V(s, q.by + y))); }
      const cmp = (a, b2) => a.localeCompare(b2, 'ko') * (q.desc ? -1 : 1);
      if (keys.some((k, i) => i && cmp(keys[i - 1], k) > 0)) return res(false, '정렬이 안 됨', q.desc ? '내림차순 정렬' : '오름차순 정렬');
      if (!L.length) return res(false, '부분합 없음', '부분합 2개');
      const miss = A.find(([c, n, v]) => !L.some((x) => x[0] === c && x[1] === n && near(x[2], v)));
      return res(!miss && L.length === A.length, miss ? '빠지거나 다른 부분합이 있음' : L.length === A.length ? '맞음' : '부분합 개수가 다름', '두 가지 부분합이 모두 표시됨');
    },
    pivot(s, q) {
      const p = s.pivots[0]; if (!p) return res(false, '피벗 테이블 없음', q.at + ' 피벗 테이블'); const bad = [], def = one(p.x, 'pivotTableDefinition');
      const F = all((one(p.cache, 'cacheFields') || {}).x, 'cacheField').map((t) => ({ n: attr(t.a, 'name'), x: t.x, base: attr((one(t.x, 'fieldGroup') || {}).a, 'base') }));
      F.forEach((f) => { if (f.base !== undefined && F[+f.base] && one(f.x, 'rangePr')) f.n = F[+f.base].n; });   // 날짜를 묶으면 "개월(파종일자)" 같은 새 필드가 생긴다
      const names = (t) => all((one(p.x, t) || {}).x, 'field').map((f) => +attr(f.a, 'x')).filter((i) => i >= 0).map((i) => (F[i] || {}).n);
      const loc = attr((one(p.x, 'location') || {}).a, 'ref') || ''; if (loc.split(':')[0] !== q.at) bad.push('위치 ' + loc.split(':')[0]);
      const src = attr((one(p.cache, 'worksheetSource') || {}).a, 'ref'); if (src !== q.r) bad.push('원본 범위 ' + (src || '다름'));
      if (names('rowFields').join() !== q.rows.join()) bad.push('행 ' + (names('rowFields').join('·') || '없음')); if (names('colFields').join() !== q.cols.join()) bad.push('열 ' + (names('colFields').join('·') || '없음'));
      const D = all((one(p.x, 'dataFields') || {}).x, 'dataField').map((t) => [(F[+attr(t.a, 'fld')] || {}).n, attr(t.a, 'subtotal') || 'sum'].join()); if (D.join('|') !== q.vals.map((v) => v.join()).join('|')) bad.push('값 필드나 계산 방법이 다름');
      if (q.empty && attr(def.a, 'missingCaption') !== q.empty) bad.push('빈 셀 표시가 * 아님');
      if (q.months) { const g = F.filter((f) => f.n === q.months).map((f) => one(f.x, 'rangePr')).filter(Boolean); if (g.length !== 1 || attr(g[0].a, 'groupBy') !== 'months') bad.push('월 단위 그룹 아님'); }
      return res(!bad.length, bad.join(', ') || '맞음', `행 ${q.rows}, 열 ${q.cols}, 값 ${q.vals.map((v) => v[0]).join('·')}`);
    },
    scen(s, q, A, wb) {
      const L = all((one(s.x, 'scenarios') || {}).x, 'scenario'), miss = q.list.find(([n, v]) => !L.some((t) => attr(t.a, 'name') === n && all(t.x, 'inputCells').some((c) => attr(c.a, 'r') === q.cell && Math.abs(+attr(c.a, 'val') - v) < 1e-9)));
      const sum = Object.values(wb.sheets).find((w) => w !== s && Object.values(w.cells).some((c) => /^\s*(시나리오 요약|Scenario Summary)/.test(String(c.v)))), nums = sum ? Object.values(sum.cells).map((c) => c.v) : [];
      const made = sum && A.every((v) => nums.some((n) => near(n, v)));
      return res(!miss && !!made, miss ? `"${miss[0]}" 시나리오가 없거나 값이 다름` : made ? '맞음' : sum ? '요약의 결과 셀이 다름' : '요약 보고서 없음', '할증인상 15%, 할증인하 5% + 요약');
    }
  };

  // 매크로: 결과가 맞고, 그 이름의 매크로가 도형이나 단추에 연결되어 있어야 한다
  function ckMacro(wb, s, q) {
    const r = q.t === 'fx' ? CK.calc(s, q, q.A) : CK[q.t](s, q), names = [...all(s.dr, 'xdr:sp').map((t) => attr(t.a, 'macro')), ...[...s.vml.matchAll(/<x:FmlaMacro>([^<]*)/g)].map((m) => dec(m[1]))].filter(Boolean).map((n) => n.split('!').pop().split('.').pop());
    if (!r.ok) return r;
    if (!wb.vba) return res(false, '파일에 매크로가 없음 (.xlsm으로 저장했는지 확인)', `"${q.name}" 매크로`);
    return res(names.includes(q.name), names.includes(q.name) ? '맞음' : `"${q.name}" 매크로에 연결된 도형·단추 없음`, `"${q.name}" 매크로 연결`);
  }

  // ── 차트
  function readChart(x) {
    const plot = (one(x, 'c:plotArea') || {}).x || '', G = [];
    for (const k of ['barChart', 'lineChart', 'areaChart', 'pieChart', 'scatterChart', 'bar3DChart']) for (const t of all(plot, 'c:' + k)) G.push({ k, dir: val(t.x, 'c:barDir'), group: val(t.x, 'c:grouping'), marker: val(t.x.replace(/<c:ser>[\s\S]*<\/c:ser>/, ''), 'c:marker'), ax: all(t.x, 'c:axId').map((a) => attr(a.a, 'val')), ser: all(t.x, 'c:ser') });
    const pts = (t) => all((t || {}).x, 'c:pt').map((p) => [+attr(p.a, 'idx'), dec((one(p.x, 'c:v') || {}).x)]);
    const ser = G.flatMap((g) => g.ser.map((t) => ({ g, x: t.x, name: (pts(one(t.x, 'c:tx'))[0] || [])[1], cats: pts(one(t.x, 'c:cat')), sym: val((one(t.x, 'c:marker') || {}).x, 'c:symbol') })));
    const axes = all(plot, 'c:valAx').map((t) => ({ id: val(t.x, 'c:axId'), pos: val(t.x, 'c:axPos'), x: t.x }));
    const inner = plot.replace(/<c:(\w+Chart|valAx|catAx|dateAx|serAx|dTable)>[\s\S]*?<\/c:\1>/g, '');
    const tail = x.slice(x.lastIndexOf('</c:chart>'));
    return { G, ser, axes, inner, tail, title: one(x.slice(0, x.indexOf('<c:plotArea>')), 'c:title'), dtable: one(plot, 'c:dTable'), legend: one(x.slice(x.indexOf('</c:plotArea>')), 'c:legend'), round: val(x, 'c:roundedCorners') };
  }
  const CH = {
    noCat: (c, q) => { const has = c.ser.some((s) => s.cats.some(([, v]) => v === q.v)); return res(c.ser.length === 3 && !has, has ? `"${q.v}"가 표시됨` : c.ser.length === 3 ? '맞음' : '계열 개수가 다름', `"${q.v}" 제외`); },
    combo(c, q) {
      const s = c.ser.find((t) => t.name === q.s), rest = c.ser.filter((t) => t !== s); if (!s) return res(false, `"${q.s}" 계열 없음`, q.s);
      const line = s.g.k === 'lineChart' && s.sym !== 'none' && (s.sym || s.g.marker === '1'), bars = rest.length && rest.every((t) => t.g.k === 'barChart' && t.g.dir === 'col' && t.g.group === 'clustered'), sec = rest.length && !s.g.ax.some((a) => rest[0].g.ax.includes(a));
      return res(!!(line && bars && sec), !line ? '표식이 있는 꺾은선형이 아님' : !bars ? '나머지 계열이 묶은 세로 막대형이 아님' : sec ? '맞음' : '보조 축이 아님', `"${q.s}" 표식이 있는 꺾은선형 + 보조 축`);
    },
    title(c, q) {
      const x = c.title ? c.title.x : '', t = all(x, 'a:t').map((e) => dec(e.x)).join('').trim(), bad = []; if (t !== q.v) bad.push(t ? `제목 "${t}"` : '제목 없음');
      const P = [...x.matchAll(/<a:(?:rPr|defRPr)(\s[^>]*?)?(?:\/>|>([\s\S]*?)<\/a:(?:rPr|defRPr)>)/g)].map((m) => ({ a: m[1] || '', x: m[2] || '' })).reverse(), get = (f) => { for (const p of P) { const v = f(p); if (v !== undefined) return v; } };
      if (q.font && get((p) => attr((one(p.x, 'a:ea') || {}).a, 'typeface')) !== q.font && get((p) => attr((one(p.x, 'a:latin') || {}).a, 'typeface')) !== q.font) bad.push('글꼴이 다름'); if (q.size && +get((p) => attr(p.a, 'sz')) !== q.size * 100) bad.push('크기가 다름'); if (q.bold && get((p) => attr(p.a, 'b')) !== '1') bad.push('굵게 아님');
      return res(!bad.length, bad.join(', ') || '맞음', `"${q.v}"${q.font ? ` ${q.font} ${q.size} 굵게` : ''}`);
    },
    titleRef(c, q) { const f = c.title && one(c.title.x, 'c:strRef'), r = f ? dec((one(f.x, 'c:f') || {}).x) : ''; return res(r.replace(/\$/g, '').split('!').pop() === q.v, r || (c.title ? '셀과 연동되지 않음' : '제목 없음'), `=차트작업!$A$1`); },
    label(c, q) {
      const s = c.ser.find((t) => t.name === q.s); if (!s) return res(false, `"${q.s}" 계열 없음`, q.cat); const i = (s.cats.find(([, v]) => v === q.cat) || [])[0], L = one(s.x, 'c:dLbls'), many = c.ser.filter((t) => { const d = one(t.x, 'c:dLbls'); return d && val(d.x.replace(/<c:dLbl>[\s\S]*<\/c:dLbl>/, ''), 'c:showVal') === '1'; }).length;
      const pts = c.ser.flatMap((t) => all((one(t.x, 'c:dLbls') || {}).x, 'c:dLbl').filter((d) => val(d.x, 'c:showVal') === '1').map((d) => [t, +val(d.x, 'c:idx'), val(d.x, 'c:dLblPos')]));
      const ok = L && !many && pts.length === 1 && pts[0][0] === s && pts[0][1] === i, pos = !q.pos || (ok && pts[0][2] === q.pos);
      return res(!!(ok && pos), many ? '다른 요소에도 레이블이 있음' : !pts.length ? '데이터 레이블 없음' : ok ? (pos ? '맞음' : '위쪽이 아님') : '다른 요소에 표시됨', `"${q.s}"의 "${q.cat}"만${q.pos ? ' 위쪽' : ''}`);
    },
    legend(c, q) { const p = c.legend ? val(c.legend.x, 'c:legendPos') || 'r' : null, n = { b: '아래쪽', t: '위쪽', r: '오른쪽', l: '왼쪽' }, r = !q.round || c.round === '1'; return res(p === q.pos && r, p !== q.pos ? (p ? '범례 ' + (n[p] || p) : '범례 없음') : r ? '맞음' : '둥근 모서리 아님', `범례 ${n[q.pos]}${q.round ? ', 둥근 모서리' : ''}`); },
    type(c, q) { const ok = c.G.length === 1 && c.G[0].k === 'barChart' && c.G[0].dir === q.bar && c.G[0].group === q.group; return res(ok, ok ? '맞음' : '차트 종류가 다름', q.bar === 'bar' ? '묶은 가로 막대형' : '누적 세로 막대형'); },
    major(c, q) { const v = c.axes[0] && val(c.axes[0].x, 'c:majorUnit'); return res(+v === q.v, v || '자동', String(q.v)); },
    max(c, q) { const a = c.axes.find((t) => c.G.find((g) => g.k === 'barChart' && g.ax.includes(t.id))) || c.axes[0], v = a && val(a.x, 'c:max'); return res(+v === q.v, v || '자동', String(q.v)); },
    dtable(c) { const k = c.dtable && val(c.dtable.x, 'c:showKeys') === '1'; return res(!!k, c.dtable ? (k ? '맞음' : '범례 표지 없음') : '데이터 테이블 없음', '범례 표지 포함 데이터 테이블'); },
    texture: (c) => { const ok = /<a:blipFill/.test(c.inner); return res(ok, ok ? '질감 채우기 있음' : '질감 채우기 없음', '파랑 박엽지'); },
    gridDash(c) { const g = c.axes[0] && one(c.axes[0].x, 'c:majorGridlines'), d = g && val(g.x, 'a:prstDash'); return res(d === 'dash', d || '실선', '파선'); },
    shadow: (c) => { const ok = /<a:outerShdw/.test(c.tail); return res(ok, ok ? '맞음' : '바깥쪽 그림자 없음', '바깥쪽 그림자'); },
    plotLine(c) { const s = one(c.inner, 'c:spPr'), l = s && one(s.x, 'a:ln'), ok = l && /<a:solidFill/.test(l.x) && [undefined, 'solid'].includes(val(l.x, 'a:prstDash')); return res(!!ok, ok ? '맞음' : '실선 테두리 아님', '실선 테두리'); }
  };

  const SHEETS = ['기본작업-1', '기본작업-2', '기본작업-3', '계산작업', '분석작업-1', '분석작업-2', '매크로작업', '차트작업'];
  const TIP = { typing: '띄어쓰기와 영문 대소문자까지 똑같아야 해요. 입력한 뒤 한 줄씩 대조해 보세요.', basic2: '다섯 문항이 2점씩 따로 채점돼요. 문제에 적힌 범위와 값을 다시 확인하세요.', basic3: '범위, 조건, 서식이 모두 맞아야 5점을 받아요.', calc: '지시한 함수를 모두 쓰고 범위의 모든 셀 결과가 맞아야 해요. 아래로 채울 때 참조 범위가 밀리지 않는지 보세요.', analysis: '부분점수가 없어요. 범위와 옵션을 하나씩 확인하세요.', macro: '결과와 매크로 연결이 모두 맞아야 해요. 파일은 "Excel 매크로 사용 통합 문서(.xlsm)"로 저장하세요.', chart: '다섯 문항이 2점씩 따로 채점돼요.' };

  async function gradeFile(buf, examId, fileName) {
    const ex = root.EXAMS[examId], A = (root.ANSWERS || {})[examId]; if (!ex || !A) throw new Error('이 문제지는 아직 채점할 수 없어요.');
    const wb = await readBook(buf), miss = SHEETS.filter((n) => !wb.sheets[n]); if (miss.length) throw new Error(`시트가 없거나 이름이 바뀌었어요: ${miss.join(', ')}`);
    const T = await signature(wb), other = Object.keys(root.EXAMS).find((k) => k !== examId && root.ANSWERS[k] && root.ANSWERS[k].sig === T);
    if (T !== A.sig) throw new Error(other ? `이 파일은 "${other}" 문제 파일이에요. 회차를 바꿔 주세요.` : '이 회차의 문제 파일이 아니에요. "해당회차 다운"으로 받은 파일에 풀어 주세요.');
    const L = [], s = (i) => wb.sheets[SHEETS[i]], run = (fn) => { try { return fn(); } catch (e) { return res(false, '읽지 못함', ''); } };
    const add = (id, sec, no, i, name, q, pts, tip, radar, r) => L.push({ id, sec, no, sheet: SHEETS[i], name, q, pts, tip: TIP[tip], radar, r });
    const ty = ex.typing.flatMap((r, i) => r.map((v, j) => [colS(j + 1) + (i + 3), v])), wrong = ty.filter(([c, v]) => !same(V(s(0), c), v));
    add('basic-1', 'basic', '기본작업-1', 0, '데이터 입력', '제시된 표를 [A3] 셀부터 그대로 입력하시오.', 5, 'typing', '데이터입력·서식', { ...res(!wrong.length, wrong.length ? `${wrong[0][0]}: ${show(V(s(0), wrong[0][0]))}${wrong.length > 1 ? ` 외 ${wrong.length - 1}곳` : ''}` : '맞음', wrong.length ? show(wrong[0][1]) : ''), cells: wrong.slice(0, 8).map(([c, v]) => [c, show(V(s(0), c)), show(v)]) });
    ex.basic2.forEach((q, i) => add(`basic-2-${i + 1}`, 'basic', `기본작업-2 (${i + 1})`, 1, '셀 서식', q.q, 2, 'basic2', '데이터입력·서식', run(() => CK[q.t](s(1), q, A.basic2[i], wb))));
    add('basic-3', 'basic', '기본작업-3', 2, ex.basic3.name || '조건부 서식', ex.basic3.q, 5, 'basic3', '조건부서식·필터', run(() => CK[ex.basic3.t](s(2), ex.basic3, A.basic3, wb)));
    ex.calc.forEach((q, i) => add(`calc-${i + 1}`, 'calc', `계산작업 (${i + 1})`, 3, q.fn.join(', '), q.q, 8, 'calc', '함수(계산작업)', run(() => CK.calc(s(3), q, A.calc[i]))));
    ex.analysis.forEach((q, i) => add(`analysis-${i + 1}`, 'analysis', `분석작업-${i + 1}`, 4 + i, q.name, q.q, 10, 'analysis', '데이터분석(피벗·통합)', run(() => CK[q.t](s(4 + i), q, A.analysis[i], wb))));
    ex.macro.forEach((q, i) => add(`macro-${i + 1}`, 'etc', `매크로작업 (${i + 1})`, 6, q.name, q.q, 5, 'macro', '매크로·VBA', run(() => ckMacro(wb, s(6), { ...q, A: A.macro[i] }))));
    const c = s(7).charts.length ? readChart(s(7).charts[0]) : null;
    ex.chart.forEach((q, i) => add(`chart-${i + 1}`, 'etc', `차트작업 (${i + 1})`, 7, '차트 수정', q.q, 2, 'chart', '차트작업', c ? run(() => CH[q.t](c, q)) : res(false, '차트 없음', '')));
    const sum = (f) => L.filter((x) => x.r.ok && f(x)).reduce((n, x) => n + x.pts, 0), sec = Object.fromEntries(['basic', 'calc', 'analysis', 'etc'].map((k) => [k, sum((x) => x.sec === k)])), total = sum(() => true), bad = L.filter((x) => !x.r.ok), radar = {};
    for (const k of new Set(L.map((x) => x.radar))) radar[k] = Math.round(sum((x) => x.radar === k) / L.filter((x) => x.radar === k).reduce((n, x) => n + x.pts, 0) * 100);
    return {
      items: L,
      preflight: { ok: true, fileName, checks: [{ label: '문제 파일 확인', status: 'pass', detail: `${examId}, 시트 8개` }, { label: '수식 작성', status: L.some((x) => x.sec === 'calc' && x.r.ok) ? 'pass' : 'warn', detail: `계산작업 5문항 중 ${L.filter((x) => x.sec === 'calc' && x.r.ok).length}개 맞음` }, { label: '매크로 저장', status: wb.vba ? 'pass' : 'warn', detail: wb.vba ? '매크로가 들어 있음' : '매크로가 없음 (.xlsm으로 저장해야 해요)' }] },
      gradeResult: {
        totalScore: total, passed: total >= 70, sectionScores: sec, radarStats: radar,
        deductions: bad.map((x) => ({ id: x.id, problemNo: x.no, taskName: x.name, deduction: -x.pts, detail: `${x.r.user}`, videoTimestamp: '', videoTitle: '', coachTip: x.tip, sheetName: x.sheet, targetRange: '', radarCategory: x.radar })),
        diffItems: bad.map((x) => ({ id: x.id, sheetName: x.sheet, title: `${x.no} - ${x.name}`, cells: x.r.cells && x.r.cells.length ? x.r.cells.map(([ref, u, a]) => ({ ref, userVal: u, ansVal: a, match: false })) : [{ ref: x.sheet, userVal: x.r.user, ansVal: x.r.ans, match: false }] }))
      }
    };
  }

  // 학생이 푸는 자리와 겹치지 않는 제목 셀로 어느 회차 파일인지 알아본다
  const signature = async (wb) => ['기본작업-1', '기본작업-2', '기본작업-3', '차트작업'].map((n) => String(V(wb.sheets[n], 'A1'))).join('|');

  const api = { gradeFile, readBook, signature, SHEETS, _: { box, cellsOf, colS, V, all, attr } };
  root.GRADER = api;
  if (typeof module !== 'undefined') module.exports = api;
})(typeof window === 'undefined' ? globalThis : window);
