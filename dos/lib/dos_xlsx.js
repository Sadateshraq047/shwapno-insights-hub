/* DosXlsx - writes the two DOS Excel reports in the browser (no server needed).
   Layout, fonts, colours, number format, frozen header, filter and column width copy the existing
   "DOS Report - By ... .xlsx" files. Needs fflate (lib/fflate.min.js) for the zip container.
   Works in the page (window.DosXlsx) and in node (require) so it can be tested. */
(function (root, factory) {
  if (typeof module === "object" && module.exports) module.exports = factory(require("fflate"));
  else root.DosXlsx = factory(root.fflate);
})(typeof self !== "undefined" ? self : this, function (fflate) {
  "use strict";
  const BAD = /[\u0000-\u0008\u000B\u000C\u000E-\u001F￾￿]/g;
  const esc = s => String(s).replace(BAD, "").replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
  const escA = s => esc(s).replace(/"/g, "&quot;");
  const COLS = "ABCDEFGHIJKLMNOPQRSTUVWXYZ";
  const col = i => COLS[i];                      // reports have at most 8 columns
  const u8 = s => fflate.strToU8(s);
  const tick = () => new Promise(r => setTimeout(r, 0));
  const NS = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"';

  // cell styles (same look as the reference files): 0 normal, 1 title, 2 subtitle, 3 header, 4 number "#,##0.0"
  const STYLES = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<styleSheet ' + NS + '>' +
    '<numFmts count="1"><numFmt numFmtId="164" formatCode="#,##0.0"/></numFmts>' +
    '<fonts count="4">' +
    '<font><sz val="11"/><color rgb="FF000000"/><name val="Calibri"/><family val="2"/></font>' +
    '<font><b/><sz val="14"/><color rgb="FF1F4E78"/><name val="Calibri"/><family val="2"/></font>' +
    '<font><b/><sz val="12"/><color rgb="FF000000"/><name val="Calibri"/><family val="2"/></font>' +
    '<font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/><family val="2"/></font></fonts>' +
    '<fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>' +
    '<fill><patternFill patternType="solid"><fgColor rgb="FF1F4E78"/><bgColor indexed="64"/></patternFill></fill></fills>' +
    '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>' +
    '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
    '<cellXfs count="5">' +
    '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>' +
    '<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/>' +
    '<xf numFmtId="0" fontId="2" fillId="0" borderId="0" xfId="0" applyFont="1"/>' +
    '<xf numFmtId="0" fontId="3" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/>' +
    '<xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/></cellXfs>' +
    '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>';

  /* spec = { sheets:[ { name, summary:[7 lines], note:"optional text for the blank row 8", headerRow:9|10,
                         headers:[...], kinds:["s","s","n",...], count, row(i)->array } ] }
     kinds: "s" text, "n" number written as a number when it looks like one (article no),
            "f" formatted number (#,##0.0; null = the text "Infinity") */
  async function build(spec, opt) {
    opt = opt || {};
    const sst = new Map(); let sstCount = 0;
    const si = s => { s = String(s); sstCount++; let i = sst.get(s); if (i === undefined) { i = sst.size; sst.set(s, i); } return i; };
    const parts = []; let done = false, fail = null;
    const zip = new fflate.Zip((err, chunk, final) => { if (err) fail = err; else parts.push(chunk); if (final) done = true; });
    const add = (name, level) => { const f = new fflate.ZipDeflate(name, { level: level == null ? 4 : level }); zip.add(f); return f; };
    const put = (name, text) => { const f = add(name); f.push(u8(text), true); };

    put("[Content_Types].xml", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>' +
      '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
      spec.sheets.map((s, i) => '<Override PartName="/xl/worksheets/sheet' + (i + 1) + '.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>').join("") +
      '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' +
      '<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/></Types>');
    put("_rels/.rels", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>');
    const n = spec.sheets.length;
    put("xl/_rels/workbook.xml.rels", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      spec.sheets.map((s, i) => '<Relationship Id="rId' + (i + 1) + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet' + (i + 1) + '.xml"/>').join("") +
      '<Relationship Id="rId' + (n + 1) + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' +
      '<Relationship Id="rId' + (n + 2) + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/></Relationships>');
    const q = nm => "'" + nm.replace(/'/g, "''") + "'";
    put("xl/workbook.xml", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<workbook ' + NS + ' xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
      '<bookViews><workbookView xWindow="240" yWindow="15" windowWidth="16095" windowHeight="9660"/></bookViews><sheets>' +
      spec.sheets.map((s, i) => '<sheet name="' + escA(s.name) + '" sheetId="' + (i + 1) + '" r:id="rId' + (i + 1) + '"/>').join("") + '</sheets><definedNames>' +
      spec.sheets.map((s, i) => '<definedName name="_xlnm._FilterDatabase" localSheetId="' + i + '" hidden="1">' + esc(q(s.name)) + '!$A$' + s.headerRow + ':$' + col(s.headers.length - 1) + '$' + (s.headerRow + Math.max(1, s.count)) + '</definedName>').join("") +
      '</definedNames></workbook>');
    put("xl/styles.xml", STYLES);

    for (let si_ = 0; si_ < n; si_++) {
      const sh = spec.sheets[si_], nc = sh.headers.length, last = col(nc - 1), hr = sh.headerRow;
      const lastRow = hr + Math.max(1, sh.count);
      const f = add("xl/worksheets/sheet" + (si_ + 1) + ".xml", 4);
      let head = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<worksheet ' + NS + '><dimension ref="A1:' + last + lastRow + '"/>' +
        '<sheetViews><sheetView' + (si_ === 0 ? ' tabSelected="1"' : "") + ' workbookViewId="0"><pane ySplit="' + hr + '" topLeftCell="A' + (hr + 1) + '" activePane="bottomLeft" state="frozen"/><selection pane="bottomLeft"/></sheetView></sheetViews>' +
        '<sheetFormatPr defaultRowHeight="15"/><cols><col min="1" max="' + nc + '" width="16.7109375" customWidth="1"/></cols><sheetData>';
      const sty = [1, 2, 0, 0, 0, 0, 0];
      sh.summary.forEach((t, i) => { head += '<row r="' + (i + 1) + '"><c r="A' + (i + 1) + '" s="' + sty[i] + '" t="s"><v>' + si(t) + '</v></c></row>'; });
      if (sh.note) head += '<row r="8"><c r="A8" t="s"><v>' + si(sh.note) + '</v></c></row>';
      head += '<row r="' + hr + '">' + sh.headers.map((h, c) => '<c r="' + col(c) + hr + '" s="3" t="s"><v>' + si(h) + '</v></c>').join("") + '</row>';
      f.push(u8(head), false);
      const CH = 15000; let r = hr + 1;
      for (let i0 = 0; i0 < sh.count; i0 += CH) {
        const buf = [], i1 = Math.min(sh.count, i0 + CH);
        for (let i = i0; i < i1; i++, r++) {
          const v = sh.row(i); let x = '<row r="' + r + '">';
          for (let c = 0; c < nc; c++) {
            const k = sh.kinds[c], val = v[c], ref = col(c) + r;
            if (k === "f") {
              if (val === null || val === undefined || !isFinite(val)) x += '<c r="' + ref + '" s="4" t="s"><v>' + si("Infinity") + '</v></c>';
              else x += '<c r="' + ref + '" s="4"><v>' + val + '</v></c>';
            } else if (val === null || val === undefined || val === "") { /* empty cell */ }
            else if (k === "n" && /^\d{1,15}$/.test(String(val).trim())) x += '<c r="' + ref + '"><v>' + String(val).trim() + '</v></c>';
            else x += '<c r="' + ref + '" t="s"><v>' + si(val) + '</v></c>';
          }
          buf.push(x + "</row>");
        }
        f.push(u8(buf.join("")), false);
        if (opt.onProgress) opt.onProgress(sh.name, i1, sh.count);
        await tick();
      }
      f.push(u8('</sheetData><autoFilter ref="A' + hr + ":" + last + lastRow + '"/><pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/></worksheet>'), true);
      await tick();
    }
    const sf = add("xl/sharedStrings.xml", 4);
    sf.push(u8('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<sst ' + NS + ' count="' + sstCount + '" uniqueCount="' + sst.size + '">'), false);
    let buf = [], k = 0;
    for (const s of sst.keys()) {
      buf.push('<si><t' + (/^\s|\s$|\n/.test(s) ? ' xml:space="preserve"' : "") + '>' + esc(s) + '</t></si>');
      if (++k % 20000 === 0) { sf.push(u8(buf.join("")), false); buf = []; }
    }
    sf.push(u8(buf.join("") + "</sst>"), true);
    zip.end();
    if (fail) throw fail;
    if (!done) throw new Error("zip did not finish");
    return parts;                                   // array of Uint8Array: pass to new Blob(parts)
  }
  return { build };
});
