// 작업일보 엑셀 생성 (회사 양식 레이아웃) — window.buildDailyWorkbook
(function (root) {
  const THIN = { style: 'thin', color: { argb: 'FF000000' } };
  const MED = { style: 'medium', color: { argb: 'FF000000' } };
  const ALL = { top: THIN, left: THIN, bottom: THIN, right: THIN };
  const FONT = 'Malgun Gothic';
  const COUP = ['MP(S15)', 'EP(S17,S18)'];
  const MIN_ROWS = 14;

  function safeName(s, used) {
    let n = String(s).replace(/[\[\]:*?\/\\]/g, '-').slice(0, 28) || 'Sheet';
    let base = n, i = 2;
    while (used.has(n.toLowerCase())) { n = (base.slice(0, 26) + '_' + i++); }
    used.add(n.toLowerCase());
    return n;
  }

  function cellStyle(c, o) {
    c.font = { name: FONT, size: o.size || 10, bold: !!o.bold, italic: !!o.italic, color: o.color ? { argb: o.color } : undefined };
    c.alignment = { vertical: o.v || 'middle', horizontal: o.h || 'center', wrapText: true };
    if (o.border !== false) c.border = ALL;
  }

  function put(ws, range, value, o) {
    if (range.includes(':')) ws.mergeCells(range);
    const first = range.split(':')[0];
    const c = ws.getCell(first);
    c.value = value;
    cellStyle(c, o || {});
    // 병합영역 전체 테두리
    if (range.includes(':') && (!o || o.border !== false)) {
      const [a, b] = range.split(':').map(r => ws.getCell(r));
      for (let r = a.row; r <= b.row; r++) for (let k = a.col; k <= b.col; k++) ws.getCell(r, k).border = ALL;
    }
    return c;
  }

  function outline(ws, r1, c1, r2, c2) {
    for (let r = r1; r <= r2; r++) for (let c = c1; c <= c2; c++) {
      const cell = ws.getCell(r, c), b = Object.assign({}, cell.border || ALL);
      if (r === r1) b.top = MED; if (r === r2) b.bottom = MED;
      if (c === c1) b.left = MED; if (c === c2) b.right = MED;
      cell.border = b;
    }
  }

  function formSheet(ws, rep, project) {
    ws.columns = [34, 6, 6, 26, 9, 9, 9, 11, 9, 11, 9, 11].map(w => ({ width: w }));
    ws.pageSetup = { paperSize: 9, orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 1,
      margins: { left: 0.3, right: 0.3, top: 0.4, bottom: 0.4, header: 0.2, footer: 0.2 }, horizontalCentered: true };

    put(ws, 'A1:L1', '작 업 일 보', { size: 18, bold: true, border: false });
    ws.getRow(1).height = 32;
    put(ws, 'A2:L2', '[' + (project || '') + ']', { size: 10, italic: true, border: false });
    ws.getRow(2).height = 18;

    // 3행: Date / 배관사 / 용접사 / 조공
    put(ws, 'A3:D3', 'Date :  ' + (rep.date || '') + (rep.company ? '      (업체 : ' + rep.company + ')' : ''), { h: 'left', bold: true });
    put(ws, 'E3:G3', '배관사 :  ' + (rep.piper || ''), { h: 'left', bold: true });
    put(ws, 'H3:J3', '용접사 :  ' + (rep.welder || ''), { h: 'left', bold: true });
    put(ws, 'K3:L3', '조공 :  ' + (rep.helper || ''), { h: 'left', bold: true });
    ws.getRow(3).height = 24;

    // 헤더 4~6행
    const H = { bold: true, size: 9 };
    put(ws, 'A4:A6', { richText: [
      { text: '도면 번호\n', font: { name: FONT, bold: true, size: 10 } },
      { text: '<DWG. NO.>\n', font: { name: FONT, bold: true, size: 8 } },
      { text: '예) P2AH-P-3101003-01', font: { name: FONT, bold: true, size: 8 } }] }, H);
    put(ws, 'B4:B6', 'Rev.\n번호', H);
    put(ws, 'C4:C6', '배관\n크기', H);
    put(ws, 'D4:D6', '이음번호(Weld No.)', H);
    put(ws, 'E4:F4', '용접기 번호', H);
    put(ws, 'E5:E6', '파워소스', H);
    put(ws, 'F5:F6', '헤더 넘버', H);
    put(ws, 'G4:L4', '쿠폰 번호 / Blind 쿠폰 번호', H);
    put(ws, 'G5:H5', '오전(08:00)', H);
    put(ws, 'I5:J5', '오후(14:00)', H);
    put(ws, 'K5:L5', '연장/야간(18:30)', H);
    for (let i = 0; i < 6; i++) put(ws, String.fromCharCode(71 + i) + '6', COUP[i % 2], { bold: true, size: 8 });
    [4, 5, 6].forEach(r => ws.getRow(r).height = 16);
    for (let c = 1; c <= 12; c++) for (let r = 4; r <= 6; r++) {
      ws.getCell(r, c).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF2F2F2' } };
    }

    // 데이터 행
    const rows = (rep.rows || []).filter(r => r && Object.values(r).some(v => Array.isArray(v) ? v.some(Boolean) : v));
    const n = Math.max(MIN_ROWS, rows.length);
    for (let i = 0; i < n; i++) {
      const r = 7 + i, d = rows[i] || {};
      const c = d.c || [];
      const vals = [d.dwg, d.rev, d.size, d.weld, d.ps, d.hd, c[0], c[1], c[2], c[3], c[4], c[5]];
      vals.forEach((v, k) => put(ws, ws.getCell(r, k + 1).address, v == null ? '' : String(v), { size: 10 }));
      ws.getRow(r).height = 30;
    }
    const last = 6 + n;

    // 비고 / 쿠폰제작 소비량
    const b1 = last + 1, b2 = last + 3;
    put(ws, 'A' + b1 + ':F' + b2, { richText: [
      { text: '비 고 :  ', font: { name: FONT, bold: true, size: 10 } },
      { text: rep.remark || '', font: { name: FONT, size: 10 } }] }, { h: 'left', v: 'top' });
    put(ws, 'G' + b1 + ':L' + b2, { richText: [
      { text: '쿠폰제작 소비량<Data 수집용>\n', font: { name: FONT, bold: true, size: 9 } },
      { text: 'Ex) 1.5 EP tube 200mm\n', font: { name: FONT, bold: true, size: 8, color: { argb: 'FF808080' } } },
      { text: rep.coupon || '', font: { name: FONT, size: 10 } }] }, { h: 'left', v: 'top' });
    [b1, b1 + 1, b2].forEach(r => ws.getRow(r).height = 22);
    outline(ws, 3, 1, b2, 12);

    // 하단
    const f = b2 + 1;
    ws.getRow(f).height = 26;
    put(ws, 'A' + f, 'YUNSUNG F&C', { bold: true, size: 14, color: 'FF1F4E9A', h: 'left', border: false });
    put(ws, 'G' + f + ':L' + f, '작업일보 제출 시간 : 주간 -16:00 / 연장 - 18:00 / 야간 - 20:00', { bold: true, size: 9, h: 'right', border: false });
    ws.pageSetup.printArea = 'A1:L' + f;
  }

  async function photoSheet(wb, ws, rep, fetchImage) {
    ws.columns = [{ width: 1.5 }, { width: 52 }, { width: 2 }, { width: 52 }];
    ws.pageSetup = { paperSize: 9, orientation: 'portrait', fitToPage: true, fitToWidth: 1, fitToHeight: 0,
      margins: { left: 0.3, right: 0.3, top: 0.4, bottom: 0.4, header: 0.2, footer: 0.2 } };
    put(ws, 'B1:D1', '사 진 대 지', { size: 16, bold: true, border: false });
    ws.getRow(1).height = 30;
    put(ws, 'B2:D2', 'Date : ' + (rep.date || '') + (rep.company ? '   /   업체 : ' + rep.company : '') +
      (rep.welder ? '   /   용접사 : ' + rep.welder : ''), { size: 10, border: false, h: 'left' });
    ws.getRow(2).height = 20;

    const BOX_W = 370, BOX_H = 278, ROWS = 14; // 14행 × 20px
    let r = 4;
    const photos = rep.photos || [];
    for (let i = 0; i < photos.length; i++) {
      const p = photos[i], col = i % 2 === 0 ? 1 : 3;
      if (i % 2 === 0) { for (let k = 0; k < ROWS; k++) ws.getRow(r + k).height = 15; ws.getRow(r + ROWS).height = 30; }
      const colL = col === 1 ? 'B' : 'D';
      put(ws, colL + r + ':' + colL + (r + ROWS - 1), '', {});
      try {
        const img = await fetchImage(p);
        if (!img) throw 0;
        const ratio = Math.min(BOX_W / (p.w || 4), BOX_H / (p.h || 3));
        const w = Math.round((p.w || 4) * ratio), h = Math.round((p.h || 3) * ratio);
        const id = wb.addImage(typeof img === 'string' ? { base64: img, extension: 'jpeg' } : { buffer: img, extension: 'jpeg' });
        // 가운데 정렬 오프셋 (열 52 ≈ 369px, 행 15pt = 20px)
        const offC = (369 - w) / 2 / 369, offR = (ROWS * 20 - h) / 2 / 20;
        ws.addImage(id, { tl: { col: col + Math.max(0, offC), row: r - 1 + Math.max(0, offR) }, ext: { width: w, height: h }, editAs: 'oneCell' });
      } catch (e) {
        ws.getCell(colL + r).value = '사진을 불러오지 못했습니다';
      }
      put(ws, colL + (r + ROWS), (i + 1) + '. ' + (p.cap || ''), { size: 10, h: 'left' });
      if (i % 2 === 1 || i === photos.length - 1) r += ROWS + 2;
    }
  }

  // 도면 DB에서 고른 용접의 자재·Heat 기록표 (용접 1개 × 자재 1개 = 1행)
  function trackSheet(wb, reports, used, codeName) {
    const T = [];
    for (const rep of reports) for (const r of rep.rows || []) if (r && r.src === 'db') {
      const M = r.mats && r.mats.length ? r.mats : [null];
      M.forEach(m => T.push([rep, r, m]));
    }
    if (!T.length) return;
    const ws = wb.addWorksheet(safeName('자재추적', used), { views: [{ state: 'frozen', ySplit: 3, showGridLines: false }] });
    const H = ['날짜', '업체', '용접사', '용접사 코드', '도면번호 (ISO)', 'Rev', '용접번호', 'BOM No', '품목', 'Size', 'Class', 'Short Code', 'Ident Code', 'Heat No.'];
    ws.columns = [11, 12, 9, 9, 24, 6, 9, 7, 22, 9, 7, 9, 17, 18].map(w => ({ width: w }));
    ws.pageSetup = { paperSize: 9, orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0,
      margins: { left: 0.3, right: 0.3, top: 0.4, bottom: 0.4, header: 0.2, footer: 0.2 }, printTitlesRow: '3:3' };
    put(ws, 'A1:N1', '자재 추적표 (용접별 자재 Heat No.)', { size: 14, bold: true, border: false, h: 'left' });
    ws.getRow(1).height = 26;
    const d1 = reports.map(r => r.date).filter(Boolean).sort();
    const nW = new Set(T.map(([rep, r]) => rep.id + '|' + r.iso + '|' + r.weld)).size;
    put(ws, 'A2:N2', (d1.length ? d1[0] + (d1[0] !== d1[d1.length - 1] ? ' ~ ' + d1[d1.length - 1] : '') : '') + '   /   용접 ' + nW + '개 · 자재 ' + T.filter(t => t[2]).length + '개', { size: 10, border: false, h: 'left' });
    H.forEach((h, k) => { const c = ws.getCell(3, k + 1); c.value = h; cellStyle(c, { bold: true, size: 9 }); c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF2F2F2' } }; });
    ws.getRow(3).height = 24;
    const Y = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFF2CC' } };
    T.forEach(([rep, r, m], n) => {
      const v = [rep.date, rep.company, rep.welder, rep.welderCode || '', r.dwg, r.rev, r.weld,
        m ? m.no : '', m ? (m.nm || codeName(m.t || '')) : '(자재 선택 안 함)', m ? m.size : '', m ? m.cls : '', m ? m.t : '', m ? m.id : '', m ? m.h : ''];
      v.forEach((x, k) => { const c = ws.getCell(4 + n, k + 1); c.value = x == null ? '' : String(x); cellStyle(c, { size: 9, h: k === 8 ? 'left' : 'center' }); });
      if (!m || !m.h) ws.getCell(4 + n, 14).fill = Y;
      if (!m) ws.getCell(4 + n, 9).fill = Y;
    });
    ws.autoFilter = { from: { row: 3, column: 1 }, to: { row: 3 + T.length, column: H.length } };
  }

  async function buildDailyWorkbook(ExcelJS, reports, opts) {
    const o = opts || {};
    const wb = new ExcelJS.Workbook();
    wb.creator = '작업일보 앱';
    const used = new Set();
    for (const rep of reports) {
      const d = (rep.date || '').slice(5).replace('-', '');
      const who = rep.welder || rep.company || '';
      const ws = wb.addWorksheet(safeName(d + (who ? '_' + who : ''), used), { views: [{ showGridLines: false }] });
      formSheet(ws, rep, rep.project || o.project);
      if ((rep.photos || []).length) {
        const ps = wb.addWorksheet(safeName(d + (who ? '_' + who : '') + '_사진', used), { views: [{ showGridLines: false }] });
        await photoSheet(wb, ps, rep, o.fetchImage || (async () => null));
      }
      if (o.onProgress) o.onProgress(rep);
    }
    trackSheet(wb, reports, used, o.codeName || (() => ''));
    return wb;
  }

  // 배관 크기 글자 → 숫자 인치 (2.1/2" → 2.5, 3/4" → 0.75)
  function toDI(s) {
    const t = String(s || '').replace(/["\s]/g, '');
    let m = /^(\d+)\.(\d+)\/(\d+)$/.exec(t); if (m) return +m[1] + m[2] / m[3];
    m = /^(\d+)-(\d+)\/(\d+)$/.exec(t); if (m) return +m[1] + m[2] / m[3];
    m = /^(\d+)\/(\d+)$/.exec(t); if (m) return m[1] / m[2];
    m = /^(\d+(?:\.\d+)?)/.exec(t); return m ? +m[1] : '';
  }
  // TotalWeldingJointHistory 양식 (원본 머리글 4행·158열 그대로)
  function buildTwjhWorkbook(ExcelJS, reports, tpl) {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('Sheet', { views: [{ state: 'frozen', ySplit: 4 }] });
    const NC = tpl.rows[0].length;
    ws.columns = tpl.widths.map(w => ({ width: w }));
    const B = { top: THIN, left: THIN, bottom: THIN, right: THIN };
    tpl.rows.forEach((r, i) => { const row = ws.getRow(i + 1); for (let c = 0; c < NC; c++) { const cell = row.getCell(c + 1); if (r[c] !== '') cell.value = r[c];
      cell.border = B; cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true }; cell.font = { name: 'Calibri', size: 11 }; } });
    for (const m of tpl.merges) { try { ws.mergeCells(m); } catch (e) {} }
    const H4 = tpl.rows[3], H1 = tpl.rows[0];
    const idx = (name, from) => { const i = H4.indexOf(name, from || 0); return i; };
    const C = { line: H1.indexOf('Line'), iso: H1.indexOf('ISO'), joint: H1.indexOf('Joint'), rev: H1.indexOf('Rev'), di: H1.indexOf('DI'), mc: H1.indexOf('Mat Class'),
      m1: H1.indexOf('MATERIAL-1'), m2: H1.indexOf('MATERIAL-2'), weldDate: idx('Welding'), welder: idx('Welder1'), remark: H1.indexOf('REMARK') };
    const F = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF5F5F5' } };
    let n = 0;
    for (const rep of reports) for (const r of rep.rows || []) {
      if (!r || !String(r.weld || '').trim()) continue;
      const v = new Array(NC).fill('');
      const M = r.mats || [];
      const set = (k, val) => { if (C[k] >= 0) v[C[k]] = val == null ? '' : val; };
      set('line', r.line || ''); set('iso', r.dwg || r.iso || ''); set('joint', r.weld); set('rev', r.rev || '');
      set('di', toDI(r.size)); set('mc', r.mc || (M[0] && M[0].cls) || '');
      [[C.m1, M[0]], [C.m2, M[1]]].forEach(([c, m]) => { if (c >= 0 && m) { v[c] = m.t || ''; v[c + 1] = m.id || ''; v[c + 2] = m.h || ''; } });
      if (C.weldDate >= 0 && rep.date) { const d = rep.date.split('-'); v[C.weldDate] = new Date(Date.UTC(+d[0], +d[1] - 1, +d[2])); }
      set('welder', rep.welderCode || '');
      const extra = M.slice(2).map(m => [m.t, m.id, m.h].filter(Boolean).join(' / '));
      if (C.remark >= 0) v[C.remark] = ['작업일보 ' + (rep.date || ''), rep.welder ? '용접사 ' + rep.welder : '', ...extra.map((e, k) => '자재' + (k + 3) + ': ' + e)].filter(Boolean).join(' | ');
      const row = ws.getRow(5 + n);
      v.forEach((x, c) => { const cell = row.getCell(c + 1); cell.value = x === '' ? null : x; cell.border = B; cell.fill = F; cell.font = { name: 'Calibri', size: 11 };
        cell.alignment = { horizontal: typeof x === 'number' ? 'right' : 'left', vertical: 'middle' }; if (x instanceof Date) cell.numFmt = 'yyyy-mm-dd'; });
      n++;
    }
    return { wb, n };
  }
  root.buildTwjhWorkbook = buildTwjhWorkbook;
  root.buildDailyWorkbook = buildDailyWorkbook;
})(typeof window !== 'undefined' ? window : globalThis);
