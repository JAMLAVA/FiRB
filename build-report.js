/*
 * FRPB report builder: fills an office field report template (.dotx) from report data.
 * Same code runs in the browser (window.FRPBuild) and in Node:
 *   node build-report.js report.json "Field Report 01.docx"
 * Paths inside report.json (photos, template) are relative to the report.json file.
 * No AI here. The template is the source of truth for every style; this script only
 * clones the template's own paragraphs, rows and cells and changes their text.
 */
(function (root, factory) {
  if (typeof module === 'object' && module.exports) module.exports = factory();
  else root.FRPBuild = factory();
})(typeof self !== 'undefined' ? self : this, function () {
  'use strict';

  var VERSION = 1;
  var ROLE_LABEL = { UNS: 'ARCHITECT', OWN: 'OWNER', GC: 'CONTRACTOR', STR: 'STRUCTURAL', MEP: 'MEPFP', CIV: 'CIVIL' };
  var ROW1 = ['UNS', 'OWN', 'GC'], ROW2 = ['STR', 'MEP', 'CIV'];
  var EMU_PER_IN = 914400;
  var IMG_BOX_W = 3.25, IMG_BOX_H = 2.45; // inches; 2 columns x 3 rows per page

  // ---------- small XML helpers ----------
  function esc(t) { return String(t == null ? '' : t).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;'); }
  function textOf(x) { var out = '', re = /<w:t(?: [^>]*)?>([^<]*)<\/w:t>/g, m; while ((m = re.exec(x))) out += m[1]; return out.replace(/&amp;/g, '&').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"'); }
  function stripIds(x) { return x.replace(/ w14:(paraId|textId)="[0-9A-Fa-f]+"/g, ''); }

  // Top-level children of an XML fragment for the given tags (handles nesting of the same tag).
  function children(xml, tags) {
    var out = [], re = /<(\/?)w:(p|tbl|tr|tc|sectPr|tblPr|tblGrid|sdt)\b[^>]*?(\/?)>/g, m, stack = [], start = -1;
    while ((m = re.exec(xml))) {
      var close = m[1], tag = m[2], selfc = m[3];
      if (selfc) { if (!stack.length && tags.indexOf(tag) >= 0) out.push({ tag: tag, s: m.index, e: re.lastIndex, xml: m[0] }); continue; }
      if (!close) { if (!stack.length) start = m.index; stack.push(tag); }
      else {
        stack.pop();
        if (!stack.length && tags.indexOf(tag) >= 0) out.push({ tag: tag, s: start, e: re.lastIndex, xml: xml.slice(start, re.lastIndex) });
      }
    }
    return out;
  }
  function inner(el, tag) { var a = el.indexOf('>') + 1, b = el.lastIndexOf('</w:' + tag + '>'); return el.slice(a, b); }
  function rows(tbl) { return children(inner(tbl, 'tbl'), ['tr', 'tblPr', 'tblGrid']); }
  function cells(tr) { return children(inner(tr, 'tr'), ['tc']).map(function (c) { return c.xml; }); }
  function paras(tc) { return children(inner(tc, 'tc'), ['p', 'tbl']).filter(function (c) { return c.tag === 'p'; }).map(function (c) { return c.xml; }); }
  function tcPr(tc) { var m = tc.match(/<w:tcPr>[\s\S]*?<\/w:tcPr>/); return m ? m[0] : ''; }
  function trOpen(tr) { var a = tr.indexOf('>') + 1; var m = tr.slice(a).match(/^<w:trPr>[\s\S]*?<\/w:trPr>/); return tr.slice(0, a) + (m ? m[0] : ''); }
  function pPr(p) { var m = p.match(/<w:pPr>[\s\S]*?<\/w:pPr>/); return m ? m[0] : ''; }
  function firstRunPr(p, test) {
    var re = /<w:r\b[^>]*>(<w:rPr>[\s\S]*?<\/w:rPr>)?[\s\S]*?<\/w:r>/g, m;
    while ((m = re.exec(p))) { if (!test || test(m[1] || '')) return m[1] || ''; }
    return '';
  }
  function run(rPr, text) { return '<w:r>' + (rPr || '') + '<w:t xml:space="preserve">' + esc(text) + '</w:t></w:r>'; }
  function addToPPr(pp, xml) { // insert into pPr after pStyle/keepNext ordering: put right after <w:pPr> or after pStyle
    if (!pp) return '<w:pPr>' + xml + '</w:pPr>';
    var m = pp.match(/^<w:pPr>(<w:pStyle [^>]*\/>)?/);
    return m[0] + xml + pp.slice(m[0].length);
  }
  function openP(p) { return /\/>$/.test(p.match(/^<w:p\b[^>]*>/)[0]) ? p.replace(/\/>$/, '></w:p>') : p; }
  function setPPr(p, newPPr) { var old = pPr(p); return old ? p.replace(old, newPPr) : p.replace(/^(<w:p\b[^>]*>)/, '$1' + newPPr); }
  function emptyPara(p) { var o = p.match(/^<w:p\b[^>]*>/)[0].replace(/\/>$/, '>'); return o + pPr(p) + '</w:p>'; }

  // ---------- text helpers ----------
  function two(n) { n = String(n == null ? '' : n).trim(); return /^\d$/.test(n) ? '0' + n : n; }
  function sentence(t) { t = String(t || '').trim(); if (!t) return ''; return /[.!?:)]$/.test(t) ? t : t + '.'; }
  function photoRef(list) {
    var ns = (list || []).map(Number).filter(function (n) { return n > 0; }).sort(function (a, b) { return a - b; });
    ns = ns.filter(function (n, i) { return ns.indexOf(n) === i; });
    if (!ns.length) return '';
    var parts = [], i = 0;
    while (i < ns.length) { var j = i; while (j + 1 < ns.length && ns[j + 1] === ns[j] + 1) j++; parts.push(j > i ? ns[i] + '-' + ns[j] : String(ns[i])); i = j + 1; }
    return 'Refer to ' + (ns.length > 1 ? 'Photos' : 'Photo') + ' (' + parts.join(', ') + ').';
  }

  // ---------- JPEG / PNG size ----------
  function imageSize(u8) {
    if (u8[0] === 0x89 && u8[1] === 0x50) return { w: (u8[16] << 24 | u8[17] << 16 | u8[18] << 8 | u8[19]) >>> 0, h: (u8[20] << 24 | u8[21] << 16 | u8[22] << 8 | u8[23]) >>> 0, type: 'png' };
    var i = 2, orient = 1, w = 0, h = 0;
    while (i < u8.length) {
      if (u8[i] !== 0xFF) { i++; continue; }
      var mk = u8[i + 1], len = u8[i + 2] << 8 | u8[i + 3];
      if (mk === 0xE1 && u8[i + 4] === 0x45 && u8[i + 5] === 0x78) orient = exifOrientation(u8, i + 10) || 1;
      if (mk >= 0xC0 && mk <= 0xCF && mk !== 0xC4 && mk !== 0xC8 && mk !== 0xCC) { h = u8[i + 5] << 8 | u8[i + 6]; w = u8[i + 7] << 8 | u8[i + 8]; break; }
      i += 2 + len;
    }
    return { w: w, h: h, type: 'jpeg', orientation: orient };
  }
  function exifOrientation(u8, t) {
    var le = u8[t] === 0x49, g16 = function (o) { return le ? u8[o] | u8[o + 1] << 8 : u8[o] << 8 | u8[o + 1]; }, g32 = function (o) { return le ? (u8[o] | u8[o + 1] << 8 | u8[o + 2] << 16 | u8[o + 3] << 24) >>> 0 : (u8[o] << 24 | u8[o + 1] << 16 | u8[o + 2] << 8 | u8[o + 3]) >>> 0; };
    var ifd = t + g32(t + 4), n = g16(ifd);
    for (var k = 0; k < n; k++) { var e = ifd + 2 + k * 12; if (g16(e) === 0x0112) return g16(e + 8); }
    return 1;
  }

  // ---------- template pieces ----------
  function readTemplate(docXml) {
    var b = docXml.indexOf('<w:body>') + 8, eb = docXml.lastIndexOf('</w:body>');
    var head = docXml.slice(0, b), tail = docXml.slice(eb);
    var blocks = children(docXml.slice(b, eb), ['p', 'tbl', 'sectPr']);
    var T = { head: head, tail: tail, blocks: blocks };
    function find(tag, test) { for (var i = 0; i < blocks.length; i++) if (blocks[i].tag === tag && test(textOf(blocks[i].xml), blocks[i].xml)) return i; return -1; }
    T.iTitle = find('p', function (t) { return /FIELD REPORT/i.test(t); });
    T.iHeader = find('tbl', function (t) { return /REPORT NO/i.test(t); });
    T.iPresentH = find('p', function (t) { return /PRESENT AT SITE/i.test(t); });
    T.iPresent = find('tbl', function (t) { return /ARCHITECT/i.test(t); });
    T.iObsH = find('p', function (t) { return /^OBSERVATIONS$/i.test(t.trim()); });
    T.iObs = find('tbl', function (t) { return /DESCRIPTION/i.test(t); });
    T.iOpenH = find('p', function (t) { return /open action items/i.test(t); });
    T.iOpen = find('tbl', function (t) { return /Completed/i.test(t); });
    T.iPhotosH = find('p', function (t) { return /^PHOTOS$/i.test(t.trim()); });
    T.iSect = find('sectPr', function () { return true; });
    ['iTitle', 'iHeader', 'iPresentH', 'iPresent', 'iObsH', 'iObs', 'iOpenH', 'iOpen', 'iPhotosH', 'iSect'].forEach(function (k) { if (T[k] < 0) throw new Error('Template is missing a part: ' + k.slice(1)); });

    // observations pieces
    var obs = blocks[T.iObs].xml, orows = rows(obs);
    T.obsTblPr = orows.filter(function (r) { return r.tag === 'tblPr'; })[0].xml.replace(/<w:tblpPr\b[^>]*\/>/, ''); // never float: the table must flow across pages
    T.obsGrid = orows.filter(function (r) { return r.tag === 'tblGrid'; })[0].xml;
    var otr = orows.filter(function (r) { return r.tag === 'tr'; });
    T.obsHeaderRow = otr[0].xml;
    var sec = otr[1].xml, sc = cells(sec)[0], sp = paras(sc);
    T.secTrOpen = trOpen(sec).replace(/<w:cantSplit\/>/g, '');
    T.secTcPr = tcPr(sc);
    T.secHeadP = sp[0];
    T.bulletP = sp.filter(function (p) { return /<w:numPr>/.test(p); })[0];
    T.noteRPr = firstRunPr(T.bulletP, function (r) { return !/<w:i\/>/.test(r); });
    T.actRPr = firstRunPr(T.bulletP, function (r) { return /<w:i\/>/.test(r); });
    var subs = [];
    otr.forEach(function (r) { cells(r.xml).forEach(function (c) { paras(c).forEach(function (p) { if (/<w:u w:val="single"\/>/.test(p) && !/<w:numPr>/.test(p)) subs.push(p); }); }); });
    T.subHeadP = subs.filter(function (p) { return !/EE0000/.test(p); })[0] || null;

    // open action items pieces
    var oi = blocks[T.iOpen].xml, irows = rows(oi);
    T.oiTblPr = irows.filter(function (r) { return r.tag === 'tblPr'; })[0].xml;
    T.oiGrid = irows.filter(function (r) { return r.tag === 'tblGrid'; })[0].xml;
    var itr = irows.filter(function (r) { return r.tag === 'tr'; });
    T.oiHeaderRow = itr[0].xml;
    T.oiItemRow = itr[1].xml.replace(/<w:p\b[^>]*\/>/g, function (m) { return m.replace(/\/>$/, '></w:p>'); });
    T.endRow = itr[itr.length - 1].xml;

    // present at site pieces
    var pt = blocks[T.iPresent].xml, prows = rows(pt);
    T.ptTblPr = prows.filter(function (r) { return r.tag === 'tblPr'; })[0].xml;
    T.ptGrid = prows.filter(function (r) { return r.tag === 'tblGrid'; })[0].xml;
    var ptr = prows.filter(function (r) { return r.tag === 'tr'; });
    T.ptHeadRow = ptr[0].xml; T.ptPeopleRow = ptr[1].xml;
    T.ptHeadCells = cells(ptr[0].xml); T.ptPeopleCells = cells(ptr[1].xml);
    T.personP = paras(T.ptPeopleCells[0])[0];
    return T;
  }

  // ---------- builders ----------
  var sdtId = 70000000;
  function checkboxXml(xml, checked) {
    xml = xml.replace(/<w:id w:val="-?\d+"\/>/g, function () { return '<w:id w:val="' + (sdtId++) + '"/>'; });
    xml = xml.replace(/<w14:checked w14:val="[01]"\/>/g, '<w14:checked w14:val="' + (checked ? 1 : 0) + '"/>');
    return xml.replace(/<w:t>[☐☒]<\/w:t>/g, '<w:t>' + (checked ? '☒' : '☐') + '</w:t>');
  }

  function buildHeader(T, R) {
    var x = T.blocks[T.iHeader].xml;
    var proj = [R.project.code, R.project.name].filter(Boolean).join(' | ');
    function swap(oldText, newText) { var k = '>' + oldText + '<'; if (x.indexOf(k) < 0) throw new Error('Header placeholder not found: ' + oldText); x = x.replace(k, '>' + esc(newText) + '<'); }
    swap('ABC | Project Name', proj);
    swap('01', two(R.reportNo));
    swap('00/00/2026 / 00:00 AM/PM', [R.date, R.time].filter(Boolean).join(' / '));
    swap('Name (Initials)', R.reportBy ? (R.reportBy.name + (R.reportBy.initials ? ' (' + R.reportBy.initials + ')' : '')) : '');
    // weather: the value cell of the WEATHER row
    var trs = rows(x).filter(function (r) { return r.tag === 'tr'; });
    trs.forEach(function (r) {
      if (!/>WEATHER</.test(r.xml)) return;
      var cs = cells(r.xml), vc = cs[1], vp = paras(vc)[0];
      var np = vp.replace(/<\/w:p>$/, run('', R.weather || '') + '</w:p>');
      var nvc = vc.replace(vp, np);
      x = x.replace(r.xml, r.xml.replace(vc, nvc));
    });
    return x;
  }

  function buildPresent(T, R) {
    var att = R.attendees || [];
    function groupPeople(role, always) {
      var ps = att.filter(function (a) { return a.role === role; });
      if (!always || R.onlyPresent) ps = ps.filter(function (a) { return a.present; });
      return ps;
    }
    function headCell(i, role) {
      var c = T.ptHeadCells[i] || T.ptHeadCells[0], p = paras(c)[0];
      var comp = (R.companies && R.companies[role]) || (role === 'UNS' ? 'UNION' : '');
      var label = ROLE_LABEL[role] + (comp ? ' – ' + comp.toUpperCase() : '') + ' (' + role + ')';
      var np = emptyPara(p).replace(/<\/w:p>$/, run(firstRunPr(p), label) + '</w:p>');
      return '<w:tc>' + tcPr(c) + np + '</w:tc>';
    }
    function peopleCell(i, people) {
      var c = T.ptPeopleCells[i] || T.ptPeopleCells[0];
      var ps = people.map(function (a) {
        var p = checkboxXml(T.personP, !!a.present);
        var label = a.name + (a.initials ? ' (' + a.initials + ')' : '');
        return p.replace(/<w:t>First Last \(FL\)<\/w:t>/, '<w:t>' + esc(label) + '</w:t>');
      }).join('');
      return '<w:tc>' + tcPr(c) + (ps || emptyPara(T.personP)) + '</w:tc>';
    }
    function blankCell(i, people) { var c = (people ? T.ptPeopleCells : T.ptHeadCells)[i]; return '<w:tc>' + tcPr(c) + emptyPara(paras(c)[0]) + '</w:tc>'; }
    var out = '';
    var r1 = ROW1.map(function (role) { return { role: role, people: groupPeople(role, true) }; });
    out += trOpen(T.ptHeadRow) + r1.map(function (g, i) { return headCell(i, g.role); }).join('') + '</w:tr>';
    out += trOpen(T.ptPeopleRow) + r1.map(function (g, i) { return peopleCell(i, g.people); }).join('') + '</w:tr>';
    var r2 = ROW2.map(function (role) { return { role: role, people: groupPeople(role, false) }; }).filter(function (g) { return g.people.length; });
    if (r2.length) {
      out += trOpen(T.ptHeadRow) + [0, 1, 2].map(function (i) { return r2[i] ? headCell(i, r2[i].role) : blankCell(i, false); }).join('') + '</w:tr>';
      out += trOpen(T.ptPeopleRow) + [0, 1, 2].map(function (i) { return r2[i] ? peopleCell(i, r2[i].people) : blankCell(i, true); }).join('') + '</w:tr>';
    }
    return '<w:tbl>' + T.ptTblPr + T.ptGrid + out + '</w:tbl>';
  }

  function bulletXml(T, item) {
    var note = sentence(item.text), ref = photoRef(item.photos), act = sentence(item.action);
    var p = T.bulletP, open = p.match(/^<w:p\b[^>]*>/)[0].replace(/\/>$/, '>');
    var pp = addToPPr(pPr(p).replace(/<w:keepNext\/>/g, ''), '<w:keepLines/>');
    var noteText = [note, ref].filter(Boolean).join(' ');
    var body = (noteText ? run(T.noteRPr, noteText + (act ? ' ' : '')) : '') + (act ? run(T.actRPr, act) : '');
    return open + pp + body + '</w:p>';
  }
  function headXml(T, title, sub) {
    var p = sub ? T.subHeadP : T.secHeadP;
    if (!p) p = T.secHeadP;
    var open = p.match(/^<w:p\b[^>]*>/)[0].replace(/\/>$/, '>');
    // No keep-with-next here: inside a table cell Word applies it to the whole row, keeps every row
    // with the next one and pushes the observations table off page 1.
    var pp = pPr(p).replace(/<w:keepNext\/>/g, '');
    return open + pp + run(firstRunPr(p), title) + '</w:p>';
  }
  function sectionRow(T, s) {
    var body = headXml(T, s.title, false);
    (s.items || []).forEach(function (it) { body += bulletXml(T, it); });
    (s.subsections || []).forEach(function (ss) {
      if (!(ss.items || []).length) return;
      body += headXml(T, ss.title, true);
      ss.items.forEach(function (it) { body += bulletXml(T, it); });
    });
    return T.secTrOpen + '<w:tc>' + T.secTcPr + body + '</w:tc></w:tr>';
  }
  function hasContent(s) { return (s.items || []).length || (s.subsections || []).some(function (ss) { return (ss.items || []).length; }); }

  function buildObservations(T, R, withEnd) {
    var rowsXml = (R.sections || []).filter(hasContent).map(function (s) { return sectionRow(T, s); }).join('');
    var end = withEnd ? stripIds(T.endRow).replace(/<w:gridSpan w:val="\d+"\/>/, '').replace(/<w:tcW w:w="\d+" w:type="dxa"\/>/, '<w:tcW w:w="' + (T.obsGrid.match(/w:w="(\d+)"/) || [0, '10075'])[1] + '" w:type="dxa"/>') : '';
    return '<w:tbl>' + T.obsTblPr + T.obsGrid + T.obsHeaderRow + rowsXml + end + '</w:tbl>';
  }

  function buildOpenItems(T, R) {
    var items = R.openItems || [];
    var rowsXml = items.map(function (it) {
      var cs = cells(T.oiItemRow), c0 = cs[0], c1 = cs[1];
      var p0 = paras(c0)[0], open = p0.match(/^<w:p\b[^>]*>/)[0].replace(/\/>$/, '>');
      var note = sentence(it.text), act = sentence(it.action), closed = it.closedNote ? sentence(it.closedNote) : '';
      var body = (note ? run(T.noteRPr, note + (act || closed ? ' ' : '')) : '') + (act ? run(T.actRPr, act + (closed ? ' ' : '')) : '') + (closed ? run(T.noteRPr, closed) : '');
      var np = open + pPr(p0) + body + '</w:p>';
      return trOpen(T.oiItemRow) + '<w:tc>' + tcPr(c0) + np + '</w:tc>' + checkboxXml(c1, !!it.closed) + '</w:tr>';
    }).join('');
    return '<w:tbl>' + T.oiTblPr + T.oiGrid + T.oiHeaderRow + rowsXml + stripIds(T.endRow) + '</w:tbl>';
  }

  function drawingXml(rid, id, cx, cy) {
    return '<w:r><w:rPr><w:noProof/></w:rPr><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="' + cx + '" cy="' + cy + '"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:docPr id="' + id + '" name="Photo ' + id + '"/><wp:cNvGraphicFramePr><a:graphicFrameLocks xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" noChangeAspect="1"/></wp:cNvGraphicFramePr><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="' + id + '" name="Photo ' + id + '"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="' + rid + '"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="' + cx + '" cy="' + cy + '"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>';
  }

  function buildPhotos(T, R, media) {
    var photos = (R.photos || []).slice().sort(function (a, b) { return a.n - b.n; });
    if (!photos.length) return '';
    var head = T.blocks[T.iPhotosH].xml, open = head.match(/^<w:p\b[^>]*>/)[0].replace(/\/>$/, '>');
    var hpp = addToPPr(pPr(head), '<w:pageBreakBefore/>');
    var hrun = firstRunPr(head);
    var NOB = '<w:tblBorders><w:top w:val="nil"/><w:left w:val="nil"/><w:bottom w:val="nil"/><w:right w:val="nil"/><w:insideH w:val="nil"/><w:insideV w:val="nil"/></w:tblBorders>';
    var tblPr = '<w:tblPr><w:tblW w:w="10080" w:type="dxa"/><w:jc w:val="center"/>' + NOB + '<w:tblLayout w:type="fixed"/><w:tblCellMar><w:left w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar><w:tblLook w:val="0000" w:firstRow="0" w:lastRow="0" w:firstColumn="0" w:lastColumn="0" w:noHBand="1" w:noVBand="1"/></w:tblPr><w:tblGrid><w:gridCol w:w="5040"/><w:gridCol w:w="5040"/></w:tblGrid>';
    var capRPr = '<w:rPr><w:sz w:val="18"/><w:szCs w:val="18"/></w:rPr>';
    function cell(ph) {
      var tc = '<w:tc><w:tcPr><w:tcW w:w="5040" w:type="dxa"/><w:vAlign w:val="bottom"/></w:tcPr>';
      if (!ph) return tc + '<w:p/></w:tc>';
      var imgP = '<w:p><w:pPr><w:keepNext/><w:spacing w:before="120" w:after="60" w:line="240" w:lineRule="auto"/><w:jc w:val="center"/></w:pPr>';
      var m = media[ph.n];
      if (m && !ph.omitted) {
        var s = Math.min(IMG_BOX_W / m.w, IMG_BOX_H / m.h);
        imgP += drawingXml(m.rid, 5000 + ph.n, Math.round(m.w * s * EMU_PER_IN), Math.round(m.h * s * EMU_PER_IN));
      }
      imgP += '</w:p>';
      var cap = '<w:p><w:pPr><w:spacing w:before="0" w:after="160"/><w:jc w:val="center"/></w:pPr>' + run(capRPr, 'Photo (' + ph.n + ')' + (ph.omitted ? ' – Omitted' : '')) + '</w:p>';
      return tc + imgP + cap + '</w:tc>';
    }
    var out = '';
    for (var pg = 0; pg * 6 < photos.length; pg++) {
      var chunk = photos.slice(pg * 6, pg * 6 + 6);
      // orange line on every photo page: the template's PHOTOS heading, with its title on the first page only
      out += open + hpp + (pg === 0 ? '<w:r>' + hrun + '<w:t>PHOTOS</w:t></w:r>' : '') + '</w:p>';
      var trs = '';
      for (var r = 0; r < chunk.length; r += 2) trs += '<w:tr><w:trPr><w:cantSplit/></w:trPr>' + cell(chunk[r]) + cell(chunk[r + 1]) + '</w:tr>';
      out += '<w:tbl>' + tblPr + trs + '</w:tbl>';
    }
    return out;
  }

  function buildFooter(xml, R) {
    var name = [R.project.code, R.project.name].filter(Boolean).join(' | ');
    xml = xml.replace('>ABC | Project Name, Project <', '>' + esc(name + ', Project ') + '<');
    xml = xml.replace('># 0000<', '>' + esc('# ' + (R.project.number || '')) + '<');
    return xml;
  }

  function embedData(settings, R) {
    var keep = { v: VERSION, template: R.template, project: R.project, companies: R.companies, reportNo: R.reportNo, date: R.date,
      roster: (R.attendees || []).map(function (a) { return { name: a.name, initials: a.initials, role: a.role }; }) };
    var dv = '<w:docVars><w:docVar w:name="FRPB" w:val="' + esc(JSON.stringify(keep)) + '"/></w:docVars>';
    settings = settings.replace(/<w:docVars>[\s\S]*?<\/w:docVars>/, '');
    // docVars sits after w:rsids/before w:mathPr etc.; placing it before </w:settings> breaks schema order, so put it before <w:rsids> or <w:themeFontLang>
    var anchors = ['<w:rsids>', '<m:mathPr', '<w:attachedSchema', '<w:themeFontLang', '<w:clrSchemeMapping', '<w:decimalSymbol'];
    for (var i = 0; i < anchors.length; i++) { var k = settings.indexOf(anchors[i]); if (k >= 0) return settings.slice(0, k) + dv + settings.slice(k); }
    return settings.replace('</w:settings>', dv + '</w:settings>');
  }

  /**
   * Build the report.
   * @param {object} R report data (see README / procedure for the schema)
   * @param {ArrayBuffer|Uint8Array|Buffer} templateData the .dotx file
   * @param {object} images map photo number -> Uint8Array (JPEG or PNG), already upright
   * @param {function} JSZip the JSZip constructor
   * @returns {Promise<{data:Uint8Array, warnings:string[]}>}
   */
  function build(R, templateData, images, JSZip) {
    var warnings = [];
    R.project = R.project || {};
    return JSZip.loadAsync(templateData).then(function (zip) {
      return Promise.all([zip.file('word/document.xml').async('string'), zip.file('word/_rels/document.xml.rels').async('string'),
        zip.file('[Content_Types].xml').async('string'), zip.file('word/footer1.xml') ? zip.file('word/footer1.xml').async('string') : '',
        zip.file('word/settings.xml').async('string')]).then(function (parts) {
        var doc = parts[0], rels = parts[1], ct = parts[2], footer = parts[3], settings = parts[4];
        var T = readTemplate(doc);

        // photos -> media
        var media = {}, n = 0;
        (R.photos || []).forEach(function (ph) {
          if (ph.omitted) return;
          var u8 = images && images[ph.n];
          if (!u8) { warnings.push('Photo (' + ph.n + ') has no image file.'); return; }
          u8 = u8 instanceof Uint8Array ? u8 : new Uint8Array(u8);
          var sz = imageSize(u8);
          if (!sz.w || !sz.h) { warnings.push('Photo (' + ph.n + ') could not be read.'); return; }
          if (sz.orientation && sz.orientation !== 1) warnings.push('Photo (' + ph.n + ') has EXIF orientation ' + sz.orientation + '; it should be turned upright before building.');
          var ext = sz.type === 'png' ? 'png' : 'jpg', name = 'frpb_photo' + ph.n + '.' + ext, rid = 'rIdFRPB' + ph.n;
          zip.file('word/media/' + name, u8, { createFolders: false });
          rels = rels.replace('</Relationships>', '<Relationship Id="' + rid + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/' + name + '"/></Relationships>');
          media[ph.n] = { rid: rid, w: sz.w, h: sz.h }; n++;
        });
        if (!/<Default Extension="jpg"/i.test(ct)) ct = ct.replace('<Default ', '<Default Extension="jpg" ContentType="image/jpeg"/><Default ');
        if (!/<Default Extension="png"/i.test(ct)) ct = ct.replace('<Default ', '<Default Extension="png" ContentType="image/png"/><Default ');
        ct = ct.replace('application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml', 'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml');

        // every photo must be called out (AI reports); list any that are not
        if ((R.sections || []).some(function (s) { return JSON.stringify(s).indexOf('"photos":[') >= 0; })) {
          var used = {}; JSON.stringify(R.sections).replace(/"photos":\[([^\]]*)\]/g, function (_, l) { l.split(',').forEach(function (x) { used[+x] = 1; }); });
          (R.photos || []).forEach(function (ph) { if (!ph.omitted && !used[ph.n]) warnings.push('Photo (' + ph.n + ') is not called out in the observations.'); });
        }

        var hasOpen = (R.openItems || []).length > 0;
        var B = T.blocks, body = '';
        body += B[T.iTitle].xml;
        body += buildHeader(T, R);
        body += B[T.iPresentH].xml;
        body += buildPresent(T, R);
        body += B[T.iObsH].xml;
        body += buildObservations(T, R, !hasOpen);
        if (hasOpen) {
          body += '<w:p/>' + B[T.iOpenH].xml;
          for (var k = T.iOpenH + 1; k < T.iOpen; k++) body += B[k].xml; // template spacer
          body += buildOpenItems(T, R);
        }
        body += buildPhotos(T, R, media);
        body += B[T.iSect].xml;
        zip.file('word/document.xml', T.head + stripIds(body) + T.tail, { createFolders: false });
        zip.file('word/_rels/document.xml.rels', rels, { createFolders: false });
        zip.file('[Content_Types].xml', ct, { createFolders: false });
        if (footer) zip.file('word/footer1.xml', buildFooter(footer, R), { createFolders: false });
        zip.file('word/settings.xml', embedData(settings, R).replace(/<w:attachedTemplate [^>]*\/>/, ''), { createFolders: false });
        Object.keys(zip.files).forEach(function (k) { if (zip.files[k].dir) delete zip.files[k]; });
        return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' }).then(function (data) { return { data: data, warnings: warnings }; });
      });
    });
  }

  // ---------- reading a previous report (for the next one) ----------
  // Split a paragraph into its plain note and its bold-italic action item. Old photo references are
  // dropped: they point at the previous report's photos, not this one's.
  function splitBullet(p) {
    var re = /<w:r\b[^>]*>(?:<w:rPr>([\s\S]*?)<\/w:rPr>)?[\s\S]*?<\/w:r>/g, m, note = '', act = '';
    while ((m = re.exec(p))) { var rp = m[1] || '', t = textOf(m[0]); if (/<w:b\/>/.test(rp) && /<w:i\/>/.test(rp)) act += t; else note += t; }
    note = note.replace(/\s*Refer to Photos? \([^)]*\)\.?/g, '').replace(/\s*\(Photos? [^)]*\)/g, '').replace(/\s*Closed \d{1,2}\/\d{1,2}\/\d{2,4}\.?\s*$/, '').replace(/\s+/g, ' ').trim();
    return { text: note, action: act.replace(/\s+/g, ' ').trim() };
  }

  /** Read a report this tool made: project data, still-open items from its table, and the action items it raised. */
  function readPrevious(docxData, JSZip) {
    return JSZip.loadAsync(docxData).then(function (zip) {
      var footers = Object.keys(zip.files).filter(function (n) { return /^word\/footer\d*\.xml$/.test(n); });
      return Promise.all([zip.file('word/document.xml').async('string'), zip.file('word/settings.xml') ? zip.file('word/settings.xml').async('string') : ''].concat(footers.map(function (n) { return zip.file(n).async('string'); }))).then(function (p) {
        var doc = p[0], settings = p[1], info = { data: null, legacy: null, openItems: [], newActions: [] };
        var m = settings.match(/<w:docVar w:name="FRPB" w:val="([^"]*)"\/>/);
        if (m) { try { info.data = JSON.parse(m[1].replace(/&quot;/g, '"').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&amp;/g, '&')); } catch (e) { } }
        var b = doc.indexOf('<w:body>') + 8, blocks = children(doc.slice(b, doc.lastIndexOf('</w:body>')), ['p', 'tbl', 'sectPr']);
        blocks.forEach(function (bl) {
          if (bl.tag !== 'tbl') return;
          var t = textOf(bl.xml);
          if (/Completed/.test(t) && /Action Item/.test(t)) {
            rows(bl.xml).filter(function (r) { return r.tag === 'tr'; }).forEach(function (r, i) {
              var cs = cells(r.xml); if (i === 0 || cs.length < 2) return;
              var it = splitBullet(paras(cs[0])[0] || ''); if (!it.text && !it.action) return;
              var closed = /w14:checked w14:val="1"/.test(cs[1]) || /☒/.test(textOf(cs[1]));
              if (!closed) info.openItems.push(it);
            });
          } else if (/DESCRIPTION/.test(t)) {
            rows(bl.xml).filter(function (r) { return r.tag === 'tr'; }).forEach(function (r) {
              cells(r.xml).forEach(function (c) {
                paras(c).forEach(function (pp) { if (!/<w:numPr>/.test(pp)) return; var it = splitBullet(pp); if (it.action) info.newActions.push(it); });
              });
            });
          }
        });
        if (!info.data) info.legacy = readLegacy(blocks, p.slice(2).map(textOf).join(' '));
        return info;
      });
    });
  }

  // Older reports (made before this page): project line, report number, companies and Present at Site,
  // read from the header table, the checkbox table and the footer.
  function roleOf(label) {
    var l = label.toUpperCase();
    if (/ARCHITECT/.test(l)) return 'UNS';
    if (/OWNER/.test(l)) return 'OWN';
    if (/STRUCT/.test(l)) return 'STR';
    if (/MEP|MECH|ELEC|PLUMB|FIRE/.test(l)) return 'MEP';
    if (/CIVIL/.test(l)) return 'CIV';
    return 'GC';
  }
  function readLegacy(blocks, footerText) {
    var L = { project: { code: '', name: '', number: '', address: '' }, reportNo: '', companies: {}, roster: [], template: 'single' };
    blocks.forEach(function (bl) {
      if (bl.tag !== 'tbl') return;
      var trs = rows(bl.xml).filter(function (r) { return r.tag === 'tr'; });
      var t = textOf(bl.xml);
      if (/REPORT NO/i.test(t) && /PROJECT/i.test(t)) {
        trs.forEach(function (r) {
          var cs = cells(r.xml).map(function (c) { return textOf(c).trim(); });
          for (var i = 0; i + 1 < cs.length; i++) {
            var k = cs[i].toUpperCase(), v = cs[i + 1];
            if (k === 'PROJECT' && v) { var m = v.split('|'); if (m.length > 1) { L.project.code = m[0].trim(); L.project.name = m.slice(1).join('|').trim(); } else L.project.name = v; }
            if (/^REPORT NO/.test(k) && v) L.reportNo = v.replace(/\D/g, '');
            if (k === 'ADDRESS' && v) L.project.address = v;
          }
        });
      } else if (/[☐☒]/.test(t)) {
        var labels = [];
        trs.forEach(function (r) {
          cells(r.xml).forEach(function (c, ci) {
            var ps = paras(c).map(function (p) { return { text: textOf(p).trim(), on: /w14:checked w14:val="1"/.test(p) || /☒/.test(textOf(p)) }; });
            var boxes = ps.filter(function (x) { return /^[☐☒]/.test(x.text); });
            if (!boxes.length) {
              var lab = ps.map(function (x) { return x.text; }).join(' ').trim();
              if (lab) {
                labels[ci] = lab;
                var cm = lab.match(/[–-]\s*(.+?)\s*\(([A-Z]{2,4})\)\s*$/), role = roleOf(lab);
                if (cm && !/^NAME$/i.test(cm[1]) && role !== 'UNS') L.companies[role] = cm[1];
              }
              return;
            }
            boxes.forEach(function (x) {
              var m = x.text.replace(/^[☐☒]\s*/, '').match(/^(.*?)\s*(?:\(([A-Za-z]{1,4})\))?\s*$/), name = m ? m[1].trim() : '';
              if (!name || /^First Last$/i.test(name)) return;
              L.roster.push({ name: name, initials: m[2] ? m[2].toUpperCase() : '', role: roleOf(labels[ci] || ''), present: x.on });
            });
          });
        });
      }
    });
    var fm = (footerText || '').match(/Project\s*#\s*([A-Za-z0-9-]+?)(?=Page\b|\s|$)/);
    if (fm) L.project.number = fm[1];
    return (L.project.name || L.roster.length) ? L : null;
  }

  var api = { build: build, readPrevious: readPrevious, photoRef: photoRef, imageSize: imageSize, version: VERSION };

  // ---------- Node CLI ----------
  if (typeof module === 'object' && module.exports && typeof require === 'function' && require.main === module) {
    var fs = require('fs'), path = require('path');
    var JSZipN; try { JSZipN = require(path.join(__dirname, 'lib', 'jszip.min.js')); } catch (e) { JSZipN = require('jszip'); }
    var args = process.argv.slice(2);
    if (!args[0]) { console.error('Usage: node build-report.js report.json [output.docx]'); process.exit(2); }
    var rp = path.resolve(args[0]), dir = path.dirname(rp), R = JSON.parse(fs.readFileSync(rp, 'utf8'));
    var tfile = R.templateFile || path.join(__dirname, 'templates', R.template === 'multi' ? 'multiple-buildings.dotx' : 'single-building.dotx');
    var tpath = path.isAbsolute(tfile) ? tfile : (fs.existsSync(path.join(dir, tfile)) ? path.join(dir, tfile) : path.join(__dirname, tfile));
    var imgs = {};
    (R.photos || []).forEach(function (ph) { if (ph.omitted || !ph.file) return; var f = path.isAbsolute(ph.file) ? ph.file : path.join(dir, ph.file); if (fs.existsSync(f)) imgs[ph.n] = new Uint8Array(fs.readFileSync(f)); });
    var out = args[1] || path.join(dir, 'Field Report ' + two(R.reportNo) + '.docx');
    build(R, fs.readFileSync(tpath), imgs, JSZipN).then(function (res) {
      fs.writeFileSync(out, res.data);
      console.log('Wrote ' + out);
      res.warnings.forEach(function (w) { console.log('WARNING: ' + w); });
    }).catch(function (e) { console.error('ERROR: ' + e.message); process.exit(1); });
  }
  return api;
});
