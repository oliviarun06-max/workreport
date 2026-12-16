// ISO 도면 PDF에서 ISO 번호, Rev, 용접번호(육각형 안 번호), BOM(자재표)을 읽습니다. (pdf.js 3.x 사용)
(function (root) {
  const WELD_RE = /^\d{1,3}(-\d{1,2})?[A-Z]{0,3}$/;
  const ISO_RE = /[A-Z0-9]{2,6}-[A-Z]{1,5}-\d{5,8}-\d{2}/;

  const mul = (m, n) => [m[0] * n[0] + m[2] * n[1], m[1] * n[0] + m[3] * n[1], m[0] * n[2] + m[2] * n[3], m[1] * n[2] + m[3] * n[3], m[0] * n[4] + m[2] * n[5] + m[4], m[1] * n[4] + m[3] * n[5] + m[5]];
  const ap = (m, x, y) => [m[0] * x + m[2] * y + m[4], m[1] * x + m[3] * y + m[5]];

  function collectSegments(O, ops) {
    const segs = [];
    let ctm = [1, 0, 0, 1, 0, 0];
    const stack = [];
    for (let i = 0; i < ops.fnArray.length; i++) {
      const fn = ops.fnArray[i], a = ops.argsArray[i];
      if (fn === O.save) stack.push(ctm);
      else if (fn === O.restore) ctm = stack.pop() || [1, 0, 0, 1, 0, 0];
      else if (fn === O.transform) ctm = mul(ctm, a);
      else if (fn === O.paintFormXObjectBegin) { stack.push(ctm); if (a && a[0]) ctm = mul(ctm, a[0]); }
      else if (fn === O.paintFormXObjectEnd) ctm = stack.pop() || [1, 0, 0, 1, 0, 0];
      else if (fn === O.constructPath) {
        const pops = a[0], c = a[1];
        let k = 0, cur = null, start = null;
        const line = (p, q) => segs.push([p[0], p[1], q[0], q[1]]);
        for (const op of pops) {
          if (op === O.moveTo) { cur = ap(ctm, c[k], c[k + 1]); start = cur; k += 2; }
          else if (op === O.lineTo) { const p = ap(ctm, c[k], c[k + 1]); if (cur) line(cur, p); cur = p; k += 2; }
          else if (op === O.curveTo) { const p = ap(ctm, c[k + 4], c[k + 5]); if (cur) line(cur, p); cur = p; k += 6; }
          else if (op === O.curveTo2 || op === O.curveTo3) { const p = ap(ctm, c[k + 2], c[k + 3]); if (cur) line(cur, p); cur = p; k += 4; }
          else if (op === O.rectangle) {
            const x = c[k], y = c[k + 1], w = c[k + 2], h = c[k + 3]; k += 4;
            const P = [ap(ctm, x, y), ap(ctm, x + w, y), ap(ctm, x + w, y + h), ap(ctm, x, y + h)];
            for (let j = 0; j < 4; j++) line(P[j], P[(j + 1) % 4]);
            cur = start = P[0];
          } else if (op === O.closePath) { if (cur && start) line(cur, start); cur = start; }
        }
      }
    }
    return segs;
  }

  // 글자 주위 도형: 육각형(좌우 끝이 위·아래 빗변으로 모이는 꼭짓점) / 사각형(좌우 세로변)
  function shapeAround(t, segs) {
    const th = t.h, tw = t.w, cx = t.x + tw / 2, cy = t.y + th * 0.35;
    const bx = tw / 2 + th * 1.6, by = th * 1.3;
    let hzU = 0, hzD = 0, vL = 0, vR = 0, lu = 0, ld = 0, ru = 0, rd = 0;
    for (const [x0, y0, x1, y1] of segs) {
      if (!(Math.abs(x0 - cx) < bx && Math.abs(x1 - cx) < bx && Math.abs(y0 - cy) < by && Math.abs(y1 - cy) < by)) continue;
      const L = Math.hypot(x1 - x0, y1 - y0);
      if (L < th * 0.3 || L > th * 3) continue;
      const ang = Math.abs(Math.atan2(y1 - y0, x1 - x0) * 180 / Math.PI) % 180;
      if (ang < 8 || ang > 172) {
        const my = (y0 + y1) / 2;
        if (Math.min(x0, x1) < cx + 1 && Math.max(x0, x1) > cx - 1) { if (my - cy > th * 0.45) hzU++; else if (cy - my > th * 0.45) hzD++; }
      } else if (ang > 82 && ang < 98) {
        const mx = (x0 + x1) / 2;
        if (Math.min(y0, y1) < cy && Math.max(y0, y1) > cy) { if (mx < t.x - 0.3) vL++; else if (mx > t.x + tw + 0.3) vR++; }
      } else if (ang > 25 && ang < 155) {
        for (const [[px, py], [qx, qy]] of [[[x0, y0], [x1, y1]], [[x1, y1], [x0, y0]]]) {
          if (Math.abs(py - cy) > th * 0.3) continue;
          if (px < t.x - 0.5 && qx > px) { if (qy > py) lu++; else ld++; }
          if (px > t.x + tw + 0.5 && qx < px) { if (qy > py) ru++; else rd++; }
        }
      }
    }
    const hz = hzU > 0 && hzD > 0;
    const box = hz && vL > 0 && vR > 0;
    return { hex: hz && !box && lu && ld && ru && rd, box };
  }

  const padWeld = s => s.replace(/^(\d+)/, m => m.length < 2 ? m.padStart(2, '0') : m);
  const natural = (a, b) => a.localeCompare(b, 'en', { numeric: true });

  function parseBom(items) {
    const heads = items.filter(t => /^COMPONENT/i.test(t.t));
    const out = [];
    heads.sort((a, b) => b.y - a.y);
    heads.forEach((hd, hi) => {
      const line = items.filter(t => Math.abs(t.y - hd.y) < 1.5 && t.x > hd.x - 80 && t.x < hd.x + 500);
      const col = n => { const f = line.find(t => n.test(t.t)); return f ? f.x : null; };
      const C = [['no', col(/^NO\.?$/i)], ['desc', hd.x], ['size', col(/^SIZE$/i)], ['qty', col(/^Q'?TY$/i)], ['spec', col(/SPEC/i)], ['code', col(/^SHORT/i)], ['ident', col(/^ITEM$/i)]]
        .filter(c => c[1] != null).sort((a, b) => a[1] - b[1]);
      if (C.length < 4) return;
      const noX = (C.find(c => c[0] === 'no') || C[0])[1];
      const nextY = hi + 1 < heads.length ? heads[hi + 1].y : -1e9;
      const above = items.filter(t => /MATERIALS/i.test(t.t) && t.y > hd.y && t.y - hd.y < 20 && Math.abs(t.x - noX) < 30)[0];
      const sec = above && /ERECTION/i.test(above.t) ? 'E' : 'F';
      const rowsIt = items.filter(t => t.y < hd.y - 1 && t.y > nextY + 1 && t.x >= noX - 3 && t.x < C[C.length - 1][1] + 120 && !/MATERIALS/i.test(t.t));
      const lines = [];
      rowsIt.sort((a, b) => b.y - a.y || a.x - b.x).forEach(t => {
        const L = lines.find(l => Math.abs(l.y - t.y) < 1.5);
        if (L) L.it.push(t); else lines.push({ y: t.y, it: [t] });
      });
      let cur = null, lastY = hd.y;
      for (const L of lines) {
        if (lastY - L.y > 30) break; // 표 끝
        lastY = L.y;
        const r = {};
        L.it.sort((a, b) => a.x - b.x).forEach(t => {
          let k = C[0][0];
          for (const c of C) if (t.x >= c[1] - 1.5) k = c[0];
          r[k] = (r[k] ? r[k] + ' ' : '') + t.t;
        });
        if (r.no && /^\d+$/.test(r.no.trim())) {
          cur = { no: r.no.trim(), sec, desc: r.desc || '', size: r.size || '', qty: r.qty || '', spec: r.spec || '', code: r.code || '', ident: r.ident || '' };
          out.push(cur);
        } else if (cur && r.desc && !r.no) cur.desc += (cur.desc.endsWith('-') ? '' : ' ') + r.desc;
      }
    });
    out.forEach(b => { for (const k in b) b[k] = String(b[k]).replace(/\s+/g, ' ').trim(); });
    // SHORT CODE와 ITEM 열이 붙어 읽힌 경우 (예: "TB PC01-000000110") 나누기
    out.forEach(b => {
      const tok = (b.code + ' ' + b.ident).split(' ').filter(Boolean);
      const id = tok.find(t => /^[A-Z]{2}\d{2}-\d{6,}$/.test(t));
      if (id) { b.ident = id; b.code = tok.filter(t => t !== id).join(' '); }
    });
    return out;
  }

  async function parseIsoPdf(pdfjsLib, data, fileName) {
    const doc = await pdfjsLib.getDocument({ data, isEvalSupported: false, disableFontFace: true, useSystemFonts: false }).promise;
    try {
      const page = await doc.getPage(1);
      const [vw, vh] = [page.view[2] - page.view[0], page.view[3] - page.view[1]];
      const tc = await page.getTextContent();
      const items = tc.items.filter(i => i.str && i.str.trim()).map(i => {
        const [a, b, c, d, e, f] = i.transform;
        return { t: i.str.trim(), x: e, y: f, w: i.width, h: Math.hypot(c, d) || Math.hypot(a, b) || 6, rot: Math.abs(b) > Math.abs(a) * 0.2 };
      });
      const segs = collectSegments(pdfjsLib.OPS, await page.getOperatorList());

      const bomHead = items.find(t => /^COMPONENT/i.test(t.t));
      const bomLeft = bomHead ? bomHead.x - 40 : page.view[0] + vw * 0.66;
      const welds = [], seen = new Set(), boxes = [];
      for (const t of items) {
        if (t.rot || t.x >= bomLeft || !WELD_RE.test(t.t)) continue;
        const s = shapeAround(t, segs);
        if (s.hex) { const w = padWeld(t.t); if (!seen.has(w)) { seen.add(w); welds.push(w); } }
        else if (s.box) boxes.push(t.t);
      }
      welds.sort(natural);
      const bom = parseBom(items);

      // ISO 번호·Rev: 파일 이름 우선, 없으면 도면 안 글자
      const base = String(fileName || '').replace(/\.pdf$/i, '');
      let iso = (base.match(ISO_RE) || [])[0] || '';
      let rev = (base.match(/_r(?:ev)?\.?([0-9A-Z]+(?:-[0-9A-Z]+)?)$/i) || [])[1] || '';
      if (!iso) {
        const cands = items.filter(t => ISO_RE.test(t.t) && t.x > page.view[0] + vw * 0.6 && t.y < page.view[1] + vh * 0.15);
        if (cands.length) iso = cands.sort((a, b) => b.h - a.h)[0].t.match(ISO_RE)[0];
      }
      const pn = items.find(t => /^PIPE NAME/i.test(t.t));
      const line = pn ? pn.t.replace(/^PIPE NAME\s*:\s*/i, '').replace(/_.*$/, '') : '';
      return { iso, rev, line, welds, bom, boxes: boxes.length };
    } finally { doc.destroy(); }
  }

  root.parseIsoPdf = parseIsoPdf;
})(typeof window !== 'undefined' ? window : globalThis);
