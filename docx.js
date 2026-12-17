// 고객사 Word 양식(Weld Log, Weld Coupon Log)에 데이터를 채워 .docx를 만듭니다.
// 양식 한 장(13행)을 페이지마다 복사하고, 페이지마다 머리글(Doc. No., Page No.)을 따로 둡니다.
(function (g) {
  'use strict';
  const X = s => String(s == null ? '' : s).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
  const NS_A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
  const NS_PIC = 'http://schemas.openxmlformats.org/drawingml/2006/picture';
  const REL_IMG = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image';
  const REL_HDR = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/header';
  const CT_HDR = 'application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml';

  // 같은 깊이의 <tag>...</tag> 조각을 순서대로 찾음 (표 안의 표가 있어도 안전)
  function blocks(xml, tag) {
    const out = [], re = new RegExp('<(/?)' + tag + '(?=[\\s>/])[^>]*?(/?)>', 'g');
    let depth = 0, start = -1, m;
    while ((m = re.exec(xml))) {
      if (m[2] === '/') { if (depth === 0) out.push({ s: m.index, e: re.lastIndex }); continue; }
      if (!m[1]) { if (depth === 0) start = m.index; depth++; }
      else { depth--; if (depth === 0) out.push({ s: start, e: re.lastIndex }); }
    }
    return out.map(b => ({ ...b, x: xml.slice(b.s, b.e) }));
  }
  const inner = (xml, tag) => { const b = blocks(xml, tag)[0]; return b ? b.x : ''; };

  function runRpr(pPr, sz) {
    let r = ((pPr.match(/<w:rPr>([\s\S]*?)<\/w:rPr>/) || [])[1] || '').replace(/<w:shd [^>]*\/>|<w:highlight [^>]*\/>/g, '');
    if (sz) r = r.replace(/<w:sz w:val="\d+"\/>/g, '').replace(/<w:szCs w:val="\d+"\/>/g, '') + `<w:sz w:val="${sz}"/><w:szCs w:val="${sz}"/>`;
    return r;
  }
  // 셀 너비(twip)와 글자 수로 글자 크기(반 포인트)를 정함: 기본 8pt, 길면 최소 5pt
  function fitSize(text, w, base) {
    const n = [...String(text)].reduce((a, ch) => a + (/[\u3131-\uD79D]/.test(ch) ? 1.8 : 1), 0);
    if (!n) return base;
    const avail = Math.max(200, w - 120);
    const s = Math.floor(avail / (n * 5.6));
    return Math.max(10, Math.min(base, s));
  }

  function makeCtx() {
    return { media: [], rels: { document: [] }, docPr: 100, rid: 900 };
  }
  // 이미지 런(inline drawing). part: 'document' 또는 'headerN'
  function imgRun(ctx, part, img, maxW, maxH) {
    let m = ctx.media.find(x => x.key === img.key);
    if (!m) { m = { key: img.key, name: 'yimg' + (ctx.media.length + 1) + '.png', bytes: img.bytes }; ctx.media.push(m); }
    const rels = ctx.rels[part] || (ctx.rels[part] = []);
    let rel = rels.find(r => r.target === 'media/' + m.name);
    if (!rel) { rel = { id: 'rIdY' + (++ctx.rid), target: 'media/' + m.name }; rels.push(rel); }
    const EMU = 635; // twip -> EMU
    let cy = maxH * EMU, cx = Math.round(cy * img.w / img.h);
    if (cx > maxW * EMU) { cx = maxW * EMU; cy = Math.round(cx * img.h / img.w); }
    const id = ++ctx.docPr;
    return `<w:r><w:rPr><w:noProof/></w:rPr><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="${cx}" cy="${cy}"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:docPr id="${id}" name="img${id}"/><wp:cNvGraphicFramePr><a:graphicFrameLocks xmlns:a="${NS_A}" noChangeAspect="1"/></wp:cNvGraphicFramePr><a:graphic xmlns:a="${NS_A}"><a:graphicData uri="${NS_PIC}"><pic:pic xmlns:pic="${NS_PIC}"><pic:nvPicPr><pic:cNvPr id="${id}" name="${m.name}"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="${rel.id}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;
  }

  // 셀의 첫 문단 내용을 바꿈. v: 문자열 또는 {img}
  function fillTc(ctx, part, tc, v, opt) {
    opt = opt || {};
    const tw = tc.match(/<w:tcW w:w="(\d+)" w:type="(\w+)"/);
    let w = tw ? +tw[1] : 1000;
    if (tw && tw[2] === 'pct') w = Math.round(w / 5000 * (opt.tblW || 15478));
    const ps = blocks(tc, 'w:p');
    if (!ps.length) return tc;
    const p = ps[0].x;
    const open = p.match(/^<w:p\b[^>]*>/)[0];
    let pPr = (p.match(/<w:pPr>[\s\S]*?<\/w:pPr>/) || [''])[0];
    if (opt.center) {
      if (/<w:jc w:val="\w+"\/>/.test(pPr)) pPr = pPr.replace(/<w:jc w:val="\w+"\/>/, '<w:jc w:val="center"/>');
      else if (pPr) pPr = pPr.replace(/(<w:rPr>|<\/w:pPr>)/, '<w:jc w:val="center"/>$1');
      pPr = pPr.replace(/<w:ind [^>]*\/>/, '');
    }
    let body = '';
    if (v && typeof v === 'object' && v.img) {
      pPr = pPr.replace(/w:lineRule="exact"/, 'w:lineRule="auto"');
      body = imgRun(ctx, part, v.img, Math.max(300, w - 160), opt.imgH || 300);
    } else {
      const t = String(v == null ? '' : v);
      if (t) {
        const sz = fitSize(t, w, opt.sz || 16);
        body = `<w:r><w:rPr>${runRpr(pPr, sz)}</w:rPr><w:t xml:space="preserve">${X(t)}</w:t></w:r>`;
      }
    }
    const np = open + pPr + body + '</w:p>';
    let res = tc.slice(0, ps[0].s) + np + tc.slice(ps[0].e);
    if (opt.center && !/<w:vAlign /.test(res)) res = res.replace('</w:tcPr>', '<w:vAlign w:val="center"/></w:tcPr>');
    return res;
  }
  // 행의 셀들을 vals 순서대로 채움 (undefined면 그대로 둠)
  function fillRow(ctx, part, tr, vals, opt) {
    const tcs = blocks(tr, 'w:tc');
    let out = '', last = 0;
    tcs.forEach((tc, i) => {
      out += tr.slice(last, tc.s);
      out += vals[i] === undefined ? tc.x : fillTc(ctx, part, tc.x, vals[i], opt);
      last = tc.e;
    });
    return out + tr.slice(last);
  }

  /**
   * tplBytes: 양식 .docx (Uint8Array)
   * spec: { firstRowCell: 첫 행에서 값을 넣을 셀 번호, dataStart, dataRows, cols(데이터 열 수) }
   * groups: [{ head: 첫 행 값(도면번호/용접기), docNo, rows: [[셀 값...]] }]
   * opt: { logo: {key,bytes,w,h} | null, docNoPrefixInCell: ': ' 등 }
   */
  function buildDocx(fflate, tplBytes, spec, groups, opt) {
    opt = opt || {};
    const z = fflate.unzipSync(tplBytes);
    const S = u => fflate.strFromU8(u), U = s => fflate.strToU8(s);
    const doc = S(z['word/document.xml']);
    const hdr = S(z['word/header1.xml']);
    const ctx = makeCtx();

    const bodyS = doc.indexOf('<w:body>') + 8, bodyE = doc.lastIndexOf('</w:body>');
    const body = doc.slice(bodyS, bodyE);
    const tbl = blocks(body, 'w:tbl')[0];
    const sect = (body.match(/<w:sectPr\b[\s\S]*<\/w:sectPr>\s*$/) || [''])[0];
    if (!tbl || !sect) throw new Error('양식 파일 구조를 읽지 못했습니다');
    const trs = blocks(tbl.x, 'w:tr');
    const tblHead = tbl.x.slice(0, trs[0].s), tblTail = tbl.x.slice(trs[trs.length - 1].e);
    const ftrRef = (sect.match(/<w:footerReference[^>]*\/>/) || [''])[0];
    const sectRest = sect.replace(/^<w:sectPr\b[^>]*>/, '').replace(/<\/w:sectPr>$/, '').replace(/<w:headerReference[^>]*\/>/g, '').replace(/<w:footerReference[^>]*\/>/g, '').replace(/<w:type [^>]*\/>/g, '');

    // 머리글 셀: 0 로고, 3 Doc No 값, 7 Page 값 (2행 x 4열, 세로병합 포함 8칸)
    const hTbl = blocks(hdr, 'w:tbl')[0];
    const hTrs = hTbl ? blocks(hTbl.x, 'w:tr') : [];
    function headerXml(part, docNo, page, pages) {
      if (!hTbl || hTrs.length < 2) return hdr;
      const pre = opt.colonInValue ? ': ' : '';
      const r0 = fillRow(ctx, part, hTrs[0].x, [opt.logo ? { img: opt.logo } : undefined, undefined, undefined, pre + docNo], { sz: 20, imgH: 560 });
      const r1 = fillRow(ctx, part, hTrs[1].x, [undefined, undefined, undefined, pre + page + ' of ' + pages], { sz: 20 });
      const t = hTbl.x.slice(0, hTrs[0].s) + r0 + hTbl.x.slice(hTrs[0].e, hTrs[1].s) + r1 + hTbl.x.slice(hTrs[1].e);
      return hdr.slice(0, hTbl.s) + t + hdr.slice(hTbl.e);
    }

    const pages = [];
    groups.forEach(gp => {
      const n = Math.max(1, Math.ceil(gp.rows.length / spec.dataRows));
      for (let p = 0; p < n; p++) pages.push({ gp, p: p + 1, n, rows: gp.rows.slice(p * spec.dataRows, (p + 1) * spec.dataRows) });
    });
    if (!pages.length) throw new Error('채울 내용이 없습니다');

    const hdrParts = [];
    let out = '';
    pages.forEach((pg, k) => {
      const part = 'header' + (k + 2);
      const rid = 'rIdH' + (k + 2);
      hdrParts.push({ part, rid, xml: headerXml(part, pg.gp.docNo, pg.p, pg.n) });
      let t = tblHead;
      trs.forEach((tr, i) => {
        if (i === 0) { const v = []; v[spec.firstRowCell] = pg.gp.head; t += fillRow(ctx, 'document', tr.x, v); return; }
        const d = i - spec.dataStart;
        if (d >= 0 && d < spec.dataRows) { const row = pg.rows[d]; t += row ? fillRow(ctx, 'document', tr.x, row, { imgH: 300, center: true }) : tr.x; return; }
        t += tr.x;
      });
      t += tblTail;
      const sp = `<w:sectPr><w:headerReference w:type="default" r:id="${rid}"/>${ftrRef}${k < pages.length - 1 ? '<w:type w:val="nextPage"/>' : ''}${sectRest}</w:sectPr>`;
      if (k < pages.length - 1) out += t + `<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="20" w:lineRule="exact"/><w:rPr><w:sz w:val="2"/><w:szCs w:val="2"/></w:rPr>${sp}</w:pPr></w:p>`;
      else out += t + `<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="20" w:lineRule="exact"/><w:rPr><w:sz w:val="2"/><w:szCs w:val="2"/></w:rPr></w:pPr></w:p>` + sp;
    });
    z['word/document.xml'] = U(doc.slice(0, bodyS) + out + doc.slice(bodyE));

    // 머리글 파트, 관계, 콘텐츠 형식
    let rels = S(z['word/_rels/document.xml.rels']);
    let ct = S(z['[Content_Types].xml']);
    const addRel = (xml, id, type, target) => xml.replace('</Relationships>', `<Relationship Id="${id}" Type="${type}" Target="${target}"/></Relationships>`);
    hdrParts.forEach(h => {
      z['word/' + h.part + '.xml'] = U(h.xml);
      rels = addRel(rels, h.rid, REL_HDR, h.part + '.xml');
      ct = ct.replace('</Types>', `<Override PartName="/word/${h.part}.xml" ContentType="${CT_HDR}"/></Types>`);
      const hr = ctx.rels[h.part];
      if (hr && hr.length) {
        let x = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>';
        hr.forEach(r => { x = addRel(x, r.id, REL_IMG, r.target); });
        z['word/_rels/' + h.part + '.xml.rels'] = U(x);
      }
    });
    (ctx.rels.document || []).forEach(r => { rels = addRel(rels, r.id, REL_IMG, r.target); });
    ctx.media.forEach(m => { z['word/media/' + m.name] = m.bytes; });
    if (ctx.media.length && !/Extension="png"/i.test(ct)) ct = ct.replace('<Default ', '<Default Extension="png" ContentType="image/png"/><Default ');
    z['word/_rels/document.xml.rels'] = U(rels);
    z['[Content_Types].xml'] = U(ct);
    return { bytes: fflate.zipSync(z, { level: 6 }), pages: pages.length };
  }

  // Weld Log: 13열 [Seam, 용접기, 헤드, Filler, Program, 용접일, ID, 서명, VT일, VT서명, 합격, Borescope, Remarks]
  g.buildWeldLogDocx = (fflate, tpl, groups, opt) => buildDocx(fflate, tpl, { firstRowCell: 3, dataStart: 4, dataRows: 13 }, groups, Object.assign({ colonInValue: false }, opt));
  // Weld Coupon Log: 12열 [Seam, Tube Dia, Heat, 헤드, Program, 용접일, ID, 서명, VT일, VT서명, 합격, Remark]
  g.buildCouponLogDocx = (fflate, tpl, groups, opt) => buildDocx(fflate, tpl, { firstRowCell: 7, dataStart: 4, dataRows: 13 }, groups, Object.assign({ colonInValue: true }, opt));
})(typeof self !== 'undefined' ? self : this);
