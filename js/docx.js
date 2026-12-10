/* Export the filled-in Loop Verification Test document (.docx) built with JSZip.
 * Test 002 AI, Test 003 DI, Test 004 AO, Test 005 DO, optional Test 006 Ignition.
 * NOTE: this is a clean generic layout. To match the TIA AWL generator's
 * document exactly, replace the section/table builders below with that app's
 * Loop Check writer (same JSZip approach). */
(function (R) {
  'use strict';
  const x = s => R.cleanText(s, 5000).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));

  const run = (t, o) => {
    o = o || {};
    const rpr = (o.b ? '<w:b/>' : '') + (o.color ? `<w:color w:val="${o.color}"/>` : '') + `<w:sz w:val="${o.sz || 16}"/>`;
    return `<w:r><w:rPr>${rpr}</w:rPr><w:t xml:space="preserve">${x(t)}</w:t></w:r>`;
  };
  const para = (t, o) => { o = o || {}; return `<w:p><w:pPr>${o.style ? `<w:pStyle w:val="${o.style}"/>` : ''}${o.center ? '<w:jc w:val="center"/>' : ''}<w:spacing w:after="${o.after == null ? 80 : o.after}"/></w:pPr>${run(t, o)}</w:p>`; };
  const cell = (t, w, o) => {
    o = o || {};
    return `<w:tc><w:tcPr><w:tcW w:w="${w}" w:type="dxa"/>${o.fill ? `<w:shd w:val="clear" w:color="auto" w:fill="${o.fill}"/>` : ''}<w:vAlign w:val="center"/></w:tcPr>` +
      `<w:p><w:pPr><w:spacing w:after="0"/>${o.center ? '<w:jc w:val="center"/>' : ''}</w:pPr>${run(t, { b: o.b, color: o.color, sz: o.sz || 15 })}</w:p></w:tc>`;
  };
  function table(cols, rows) {
    const total = cols.reduce((a, c) => a + c.w, 0);
    let s = `<w:tbl><w:tblPr><w:tblW w:w="${total}" w:type="dxa"/><w:tblBorders>` +
      ['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map(b => `<w:${b} w:val="single" w:sz="4" w:color="8EA2B5"/>`).join('') +
      `</w:tblBorders><w:tblLayout w:type="fixed"/><w:tblCellMar><w:left w:w="50" w:type="dxa"/><w:right w:w="50" w:type="dxa"/></w:tblCellMar></w:tblPr><w:tblGrid>` +
      cols.map(c => `<w:gridCol w:w="${c.w}"/>`).join('') + '</w:tblGrid>';
    s += '<w:tr><w:trPr><w:tblHeader/><w:cantSplit/></w:trPr>' + cols.map(c => cell(c.h, c.w, { fill: '0F2A44', color: 'FFFFFF', b: true, center: true })).join('') + '</w:tr>';
    for (const r of rows) s += '<w:tr><w:trPr><w:cantSplit/></w:trPr>' + r.map((v, i) => {
      const o = typeof v === 'object' && v ? v : { t: v };
      return cell(o.t, cols[i].w, { fill: o.fill, center: cols[i].c, b: o.b });
    }).join('') + '</w:tr>';
    return s + '</w:tbl>';
  }
  const PF = v => v === 'Pass' ? { t: 'Pass', fill: 'C6EFCE' } : v === 'Fail' ? { t: 'Fail', fill: 'FFC7CE' } : { t: v || '' };
  const ST = { Passed: 'C6EFCE', Failed: 'FFC7CE', Issue: 'F8CBAD', 'In Progress': 'FFEB9C', 'N/A': 'D9D9D9' };
  const who = l => [l.enteredBy, l.enteredAt ? R.fmtTime(l.enteredAt) : ''].filter(Boolean).join(' · ');
  const note = l => [l.comment, l.issue ? 'ISSUE: ' + l.issue : ''].filter(Boolean).join(' / ');

  function analogRows(loops, p) {
    return loops.map(l => {
      const b = R.bands(l, p);
      const rd = k => { const c = R.checkReading(l[k], b && b['b' + k.slice(1)]); return { t: l[k], fill: c === 'pass' ? 'C6EFCE' : c ? 'FFC7CE' : '' }; };
      const bt = k => b ? R.bandText(b[k], b.dp) : '';
      return [{ t: l.tag, b: true }, l.desc, l.panel, l.slot, (l.rangeLo !== '' ? `${l.rangeLo} – ${l.rangeHi} ${l.units}` : ''),
        bt('b4'), rd('r4'), bt('b12'), rd('r12'), bt('b20'), rd('r20'), PF(l.wireBreak), { t: l.status, fill: ST[l.status] || '' }, who(l), note(l)];
    });
  }
  const ANALOG_COLS = [
    { h: 'Tag', w: 1350 }, { h: 'Description', w: 2050 }, { h: 'Panel/RIO', w: 800, c: 1 }, { h: 'Slot/Ch', w: 650, c: 1 },
    { h: 'Range', w: 1050, c: 1 }, { h: '4 mA band', w: 900, c: 1 }, { h: '4 mA read', w: 650, c: 1 }, { h: '12 mA band', w: 900, c: 1 },
    { h: '12 mA read', w: 650, c: 1 }, { h: '20 mA band', w: 900, c: 1 }, { h: '20 mA read', w: 650, c: 1 }, { h: 'Wire break', w: 650, c: 1 },
    { h: 'Result', w: 750, c: 1 }, { h: 'Tested by / date', w: 1150 }, { h: 'Comment', w: 1850 }];
  const DIG_COLS = [
    { h: 'Tag', w: 1600 }, { h: 'Description', w: 3600 }, { h: 'Panel/RIO', w: 1000, c: 1 }, { h: 'Slot/Ch', w: 900, c: 1 },
    { h: 'OFF state', w: 900, c: 1 }, { h: 'ON state', w: 900, c: 1 }, { h: 'Result', w: 900, c: 1 }, { h: 'Tested by / date', w: 1500 }, { h: 'Comment', w: 2600 }];
  const digRows = loops => loops.map(l => [{ t: l.tag, b: true }, l.desc, l.panel, l.slot, PF(l.offState), PF(l.onState), { t: l.status, fill: ST[l.status] || '' }, who(l), note(l)]);

  R.buildLoopCheckDocx = async function (p, opts) {
    opts = opts || {};
    const loops = R.sortLoops(R.liveLoops(p));
    const by = t => loops.filter(l => l.type === t);
    const s = R.stats(loops);
    let body = '';
    body += para('Loop Verification Test', { style: 'Title', sz: 40, b: true, center: true, after: 200 });
    body += table([{ h: 'Item', w: 3500 }, { h: 'Detail', w: 10500 }], [
      ['Project', p.meta.name], ['Client', p.meta.client], ['Site', p.meta.site], ['Job No.', p.meta.jobNo],
      ['Analog acceptance', `± ${p.meta.tolPct} % of instrument range at 4 / 12 / 20 mA`],
      ['Loops in scope', `${s.total} (AI ${by('AI').length}, DI ${by('DI').length}, AO ${by('AO').length}, DO ${by('DO').length}; spares excluded)`],
      ['Result summary', `${s.passed} passed, ${s.failed} failed, ${s.issue} issue, ${s.na} N/A, ${s.outstanding} outstanding`],
      ['Document generated', R.fmtTime(R.nowIso())]]);
    const section = (num, title, intro, tbl) => {
      body += `<w:p><w:r><w:br w:type="page"/></w:r></w:p>`;
      body += para(`Test ${num} – ${title}`, { style: 'Heading1', sz: 28, b: true, color: '0F2A44', after: 120 });
      body += para(intro, { sz: 18, after: 160 });
      body += tbl;
    };
    section('002', 'Analog Inputs (AI)', 'Inject 4, 12 and 20 mA at the field end of each loop and record the value displayed in the PLC/SCADA. A reading passes when it lies inside the acceptance band. Wire break: open the loop and confirm the fault is annunciated.', table(ANALOG_COLS, analogRows(by('AI'), p)));
    section('003', 'Digital Inputs (DI)', 'Operate the field contact (or simulate at the terminals) and confirm the OFF and ON states in the PLC/SCADA.', table(DIG_COLS, digRows(by('DI'))));
    section('004', 'Analog Outputs (AO)', 'Drive the output to 0, 50 and 100 % of range and record the value at the field device. A reading passes when it lies inside the acceptance band.', table(ANALOG_COLS, analogRows(by('AO'), p)));
    section('005', 'Digital Outputs (DO)', 'Command each output OFF and ON from the PLC/SCADA and confirm the field device responds.', table(DIG_COLS, digRows(by('DO'))));
    if (opts.ignition) {
      section('006', 'Ignition SCADA', 'Confirm each point on the Ignition SCADA screens: value/state displayed, alarm raised and cleared, tag historised.',
        table([{ h: 'Tag', w: 1700 }, { h: 'Description', w: 3900 }, { h: 'Type', w: 700, c: 1 }, { h: 'Display', w: 1100, c: 1 }, { h: 'Alarm', w: 1100, c: 1 }, { h: 'History', w: 1100, c: 1 }, { h: 'Initials / date', w: 1500 }, { h: 'Comment', w: 2900 }],
          loops.map(l => [{ t: l.tag, b: true }, l.desc, l.type, '', '', '', '', ''])));
    }
    body += para('', {});
    // sign-off
    body += para('Sign-off', { style: 'Heading1', sz: 24, b: true, color: '0F2A44', after: 120 });
    body += table([{ h: 'Role', w: 3000 }, { h: 'Name', w: 4000 }, { h: 'Signature', w: 4000 }, { h: 'Date', w: 3000 }],
      [['Tested by (RBE)', '', '', ''], ['Witnessed by (Client)', '', '', '']]);

    const doc = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:body>${body}<w:sectPr><w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/><w:pgMar w:top="1000" w:right="800" w:bottom="1000" w:left="800" w:header="500" w:footer="500" w:gutter="0"/></w:sectPr></w:body></w:document>`;
    const styles = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri"/><w:sz w:val="18"/></w:rPr></w:rPrDefault></w:docDefaults>
<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
<w:style w:type="paragraph" w:styleId="Title"><w:name w:val="Title"/><w:basedOn w:val="Normal"/></w:style>
<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:pPr><w:keepNext/><w:outlineLvl w:val="0"/></w:pPr></w:style></w:styles>`;
    const zip = new JSZip();
    zip.file('[Content_Types].xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>`);
    zip.file('_rels/.rels', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`);
    zip.file('word/_rels/document.xml.rels', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>`);
    zip.file('word/document.xml', doc);
    zip.file('word/styles.xml', styles);
    return zip.generateAsync({ type: 'blob', mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' });
  };
})(window.RBE);
