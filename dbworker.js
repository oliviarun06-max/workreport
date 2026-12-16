// 용접 이력(TotalWeldingJointHistory) 엑셀을 스트리밍으로 읽어 ISO별 이음·자재·Heat 목록을 만듭니다.
// 280MB 크기의 시트도 메모리에 통째로 올리지 않고 필요한 열만 뽑습니다.
importScripts('fflate.min.js');

const ENT = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" };
function unesc(s) {
  return s.replace(/&(#x[0-9a-fA-F]+|#\d+|amp|lt|gt|quot|apos);/g, (m, e) =>
    e[0] === '#' ? String.fromCodePoint(e[1] === 'x' ? parseInt(e.slice(2), 16) : +e.slice(1)) : ENT[e])
    .replace(/_x000[dD]_/g, '').replace(/\r?\n/g, ' ').trim();
}
const colIdx = L => { let n = 0; for (const ch of L) n = n * 26 + ch.charCodeAt(0) - 64; return n - 1; };
const num = v => { if (v === '' || v == null) return ''; const n = +v; return isFinite(n) ? String(Math.round(n * 1000) / 1000) : String(v); };

async function readZip(file, wanted, onText) {
  // wanted: 파일명 → true. onText(name, textChunk, final)
  const uz = new fflate.Unzip();
  uz.register(fflate.UnzipInflate);
  uz.onfile = f => {
    if (!wanted[f.name]) return;
    const dec = new TextDecoder('utf-8');
    f.ondata = (err, chunk, final) => {
      if (err) throw err;
      onText(f.name, dec.decode(chunk, { stream: !final }), final);
    };
    f.start();
  };
  const rd = file.stream().getReader();
  let done = 0;
  for (;;) {
    const { value, done: end } = await rd.read();
    if (end) { uz.push(new Uint8Array(0), true); break; }
    uz.push(value, false);
    done += value.length;
    postMessage({ type: 'progress', phase: wanted['xl/sharedStrings.xml'] ? 1 : 2, pct: done / file.size });
  }
}

function sheetPath(names) {
  return names.find(n => /^xl\/worksheets\/sheet1\.xml$/.test(n)) || names.find(n => /^xl\/worksheets\/sheet\d+\.xml$/.test(n));
}

onmessage = async e => {
  const file = e.data.file;
  try {
    // 0) 압축 안의 파일 이름 확인
    const names = [];
    await new Promise((res, rej) => {
      const uz = new fflate.Unzip(); uz.register(fflate.UnzipInflate);
      uz.onfile = f => names.push(f.name);
      const rd = file.stream().getReader();
      (async () => { for (;;) { const { value, done } = await rd.read(); if (done) { uz.push(new Uint8Array(0), true); break; } uz.push(value, false); } res(); })().catch(rej);
    });
    const SHEET = sheetPath(names);
    if (!SHEET) throw new Error('엑셀 시트를 찾지 못했습니다');

    // 1) 공유 문자열
    const sst = [];
    let buf = '';
    const takeSi = s => { const ts = []; s.replace(/<t(?:\s[^>]*)?>([\s\S]*?)<\/t>/g, (m, t) => { ts.push(t); return ''; }); sst.push(unesc(ts.join(''))); };
    if (names.includes('xl/sharedStrings.xml')) {
      await readZip(file, { 'xl/sharedStrings.xml': true }, (n, t, final) => {
        buf += t;
        let i, from = 0;
        const re = /<si>([\s\S]*?)<\/si>|<si\/>/g; let m, last = 0;
        while ((m = re.exec(buf))) { if (m[0] === '<si/>') sst.push(''); else takeSi(m[1]); last = re.lastIndex; }
        buf = buf.slice(last);
      });
    }

    // 2) 시트
    const head = {}; // 행번호 → {열번호: 값}
    let map = null;
    const isos = Object.create(null), heats = Object.create(null);
    let rowsRead = 0, joints = 0, supports = 0;
    const cellRe = /<c\s([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g;
    const val = (attrs, inner) => {
      if (inner == null) return '';
      const t = /\bt="([^"]+)"/.exec(attrs);
      if (t && t[1] === 'inlineStr') { const m = /<t(?:\s[^>]*)?>([\s\S]*?)<\/t>/.exec(inner); return m ? unesc(m[1]) : ''; }
      const v = /<v>([\s\S]*?)<\/v>/.exec(inner); if (!v) return '';
      if (t && t[1] === 's') return sst[+v[1]] ?? '';
      return unesc(v[1]);
    };
    const buildMap = () => {
      const find = (name, rowsToSearch) => {
        for (const r of rowsToSearch) { const h = head[r]; if (!h) continue; for (const k in h) if (String(h[k]).trim().toLowerCase() === name.toLowerCase()) return +k; }
        return -1;
      };
      const R1 = [1, 4, 2, 3], R4 = [4, 2, 3, 1];
      const m = {
        iso: find('ISO', R1), line: find('Line', R1), spool: find('Spool No', R1), joint: find('Joint', R1), rev: find('Rev', R1),
        sf: find('S/F', R1), di: find('DI', R1), sch: find('Sch', R1), thk: find('Thk.', R1), mc: find('Mat Class', R1), jt: find('Joint Type', R1),
        m1: find('MATERIAL-1', R1), m2: find('MATERIAL-2', R1), welder: find('Welder1', R4)
      };
      if (m.iso < 0 || m.joint < 0) throw new Error('ISO / Joint 열을 찾지 못했습니다. TotalWeldingJointHistory 엑셀이 맞는지 확인하세요');
      if (m.m1 < 0) { const a = find('Material Type', R4); if (a >= 0) m.m1 = a; }
      if (m.m2 < 0 && m.m1 >= 0) m.m2 = m.m1 + 3;
      return m;
    };
    const take = (cells, rnum) => {
      if (rnum <= 4) { head[rnum] = cells; return; }
      if (!map) map = buildMap();
      const g = k => (map[k] >= 0 ? (cells[map[k]] ?? '') : '');
      const iso = String(g('iso')).trim(); if (!iso) return;
      rowsRead++;
      const jt = String(g('jt')).trim();
      if (/^support/i.test(jt)) { supports++; return; }
      const mat = base => base >= 0 ? [String(cells[base] ?? '').trim(), String(cells[base + 1] ?? '').trim(), String(cells[base + 2] ?? '').trim()] : ['', '', ''];
      const a = mat(map.m1), b = mat(map.m2);
      const j = [String(g('joint')).trim(), String(g('sf')).trim(), num(g('di')), String(g('sch')).trim(), num(g('thk')), String(g('mc')).trim(), jt,
        String(g('welder')).trim(), a[0], a[1], a[2], b[0], b[1], b[2], String(g('spool')).trim()];
      let o = isos[iso];
      if (!o) o = isos[iso] = { rev: String(g('rev')).trim(), line: String(g('line')).trim(), j: [] };
      o.j.push(j); joints++;
      for (const m of [a, b]) if (m[1] && m[2]) { const s = heats[m[1]] || (heats[m[1]] = new Set()); s.add(m[2]); }
    };
    buf = '';
    await readZip(file, { [SHEET]: true }, (n, t, final) => {
      buf += t;
      let end;
      while ((end = buf.indexOf('</row>')) >= 0) {
        const st = buf.lastIndexOf('<row', end);
        const seg = buf.slice(st, end);
        buf = buf.slice(end + 6);
        const rn = /<row[^>]*\br="(\d+)"/.exec(seg); const rnum = rn ? +rn[1] : 0;
        const cells = {};
        let m; cellRe.lastIndex = 0;
        while ((m = cellRe.exec(seg))) {
          const ref = /\br="([A-Z]+)\d+"/.exec(m[1]); if (!ref) continue;
          const v = val(m[1], m[2]); if (v !== '') cells[colIdx(ref[1])] = v;
        }
        take(cells, rnum);
      }
      if (final) buf = '';
    });
    if (!map) throw new Error('데이터 행이 없습니다');

    const isoList = Object.keys(isos).sort();
    const heatObj = {}; for (const k in heats) heatObj[k] = [...heats[k]].sort();
    postMessage({ type: 'done', isos, isoList, heats: heatObj, stats: { rows: rowsRead, joints, supports, isos: isoList.length, idents: Object.keys(heatObj).length, cols: map } });
  } catch (err) {
    postMessage({ type: 'error', message: String(err && err.message || err) });
  }
};
