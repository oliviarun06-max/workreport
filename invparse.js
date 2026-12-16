// 재고 현황 엑셀(재고 현황 / 일일출고현황 / ISO 시트)에서 Ident별 품목·Class·Size·Heat 목록(재고 수량 포함)을 만듭니다.
(function (root) {
  const txt = v => {
    if (v == null) return '';
    if (typeof v === 'object') {
      if (v.richText) return v.richText.map(r => r.text).join('');
      if (v.result != null) return txt(v.result);
      if (v.text != null) return String(v.text);
      if (v instanceof Date) return v.toISOString().slice(0, 10);
      return '';
    }
    if (typeof v === 'number') return Number.isInteger(v) ? String(v) : String(Math.round(v * 1000) / 1000);
    return String(v).replace(/\s+/g, ' ').trim();
  };
  const norm = s => s.toLowerCase().replace(/[\s.'’]/g, '');

  function parseInventory(wb) {
    const inv = Object.create(null);
    const stat = { sheets: [], rows: 0 };
    wb.eachSheet(ws => {
      // 머리글 행 찾기 (위쪽 8행 안에 Ident Code 와 Heat 가 있는 행)
      let hr = 0, map = null;
      for (let r = 1; r <= Math.min(8, ws.rowCount); r++) {
        const row = ws.getRow(r), m = {};
        row.eachCell({ includeEmpty: false }, (c, col) => { const k = norm(txt(c.value)); if (k && !(k in m)) m[k] = col; });
        if (m['identcode'] && (m['heatno'] || m['heat'])) { hr = r; map = m; break; }
      }
      if (!map) return;
      const col = (...names) => { for (const n of names) if (map[n]) return map[n]; return 0; };
      const C = { id: col('identcode'), heat: col('heatno', 'heat'), item: col('item'), cls: col('class'), desc: col('description'), s1: col('size1', 'size'), s2: col('size2'), qty: col('qty') };
      const isStock = /재고/.test(ws.name) && C.qty;
      let n = 0;
      for (let r = hr + 1; r <= ws.rowCount; r++) {
        const row = ws.getRow(r);
        const id = txt(row.getCell(C.id).value);
        if (!/^[A-Z]{2}\d{2}-\d{6,}/i.test(id)) continue;
        const heat = C.heat ? txt(row.getCell(C.heat).value) : '';
        const o = inv[id] || (inv[id] = { it: '', cl: '', ds: '', s1: '', s2: '', h: Object.create(null) });
        const set = (k, c) => { if (c && !o[k]) { const v = txt(row.getCell(c).value); if (v) o[k] = v; } };
        if (isStock) { set('it', C.item); set('cl', C.cls); set('ds', C.desc); set('s1', C.s1); set('s2', C.s2); }
        else { set('it', C.item); set('cl', C.cls); set('s1', C.s1); set('s2', C.s2); }
        if (heat && heat !== '-') {
          if (isStock) { const q = Number(txt(row.getCell(C.qty).value)); o.h[heat] = (o.h[heat] || 0) + (isFinite(q) ? q : 0); }
          else if (!(heat in o.h)) o.h[heat] = null;
        }
        n++;
      }
      stat.sheets.push(ws.name + ' ' + n + '행'); stat.rows += n;
    });
    const out = {};
    for (const id in inv) {
      const o = inv[id];
      const hs = Object.entries(o.h).sort((a, b) => ((b[1] || 0) > 0) - ((a[1] || 0) > 0) || String(a[0]).localeCompare(String(b[0]), 'en', { numeric: true }));
      out[id] = { it: o.it, cl: o.cl, ds: o.ds, s1: o.s1, s2: o.s2, h: hs };
    }
    stat.idents = Object.keys(out).length;
    stat.heats = Object.values(out).reduce((a, o) => a + o.h.length, 0);
    return { inv: out, stat };
  }
  root.parseInventory = parseInventory;
})(typeof window !== 'undefined' ? window : globalThis);
