/* BH Project Hub - fill BH's Attachment G Excel template, as is (1 Dec 2026).
   Inputs only: the template's own formulas do retainage, totals and balance due. More than 20 SOV lines: rows are
   inserted above "Insert additional rows here", as the template's note says, and every reference below them moves down.
   build(JSZip, bytes, d) -> Uint8Array.  d = { sub, project, jobNo, subNo, costCode, pr, periodEnd ('MM/DD/YY'),
   original, cos, coFrom, coTo, previous, lines: [{ desc, scheduled, prev, this, stored }] } */
(function (root) {
  'use strict';
  var esc = function (s) { return String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;'); };
  var colNum = function (L) { var n = 0; for (var i = 0; i < L.length; i++) n = n * 26 + L.charCodeAt(i) - 64; return n; };
  var cellRe = function (ref) { return new RegExp('<c r="' + ref + '"((?:\\s[^>]*?)?)(?:/>|>[\\s\\S]*?</c>)'); };

  /* write one cell, keeping its style; null/'' clears it */
  function setCell(xml, ref, val) {
    var m = xml.match(cellRe(ref)), attrs = m ? m[1].replace(/\s+t="[^"]*"/, '') : '';
    var body = val == null || val === '' ? '<c r="' + ref + '"' + attrs + '/>'
      : typeof val === 'number' ? '<c r="' + ref + '"' + attrs + '><v>' + val + '</v></c>'
      : '<c r="' + ref + '"' + attrs + ' t="inlineStr"><is><t xml:space="preserve">' + esc(val) + '</t></is></c>';
    if (m) return xml.replace(m[0], body);
    var rn = ref.replace(/^[A-Z]+/, ''), rm = xml.match(new RegExp('<row r="' + rn + '"[^>]*?(/>|>[\\s\\S]*?</row>)'));
    if (!rm) throw new Error('Template row ' + rn + ' not found');
    var row = rm[0];
    if (/\/>$/.test(row) && !/<\/row>$/.test(row)) row = row.replace(/\/>$/, '></row>');
    var cells = row.match(/<c r="([A-Z]+)\d+"/g) || [], col = colNum(ref.replace(/\d+$/, '')), before = null;
    for (var i = 0; i < cells.length; i++) { var cl = cells[i].match(/<c r="([A-Z]+)/)[1]; if (colNum(cl) > col) { before = cells[i]; break; } }
    var nr = before ? row.replace(before, body + before) : row.replace('</row>', body + '</row>');
    return xml.replace(rm[0], nr);
  }
  /* move every row at or below `from` down by n, with its cell refs and same-sheet formula refs */
  function shiftRows(xml, from, n) {
    var bump = function (r) { r = +r; return r >= from ? r + n : r; };
    xml = xml.replace(/<row r="(\d+)"([^>]*?)(\/>|>[\s\S]*?<\/row>)/g, function (all, r, a, rest) {
      if (+r < from) return all;
      rest = rest.replace(/<c r="([A-Z]+)(\d+)"/g, function (x, c, rr) { return '<c r="' + c + bump(rr) + '"'; })
        .replace(/<f([^>]*)>([^<]*)<\/f>/g, function (x, fa, f) { return '<f' + fa + '>' + f.replace(/(\$?)([A-Z]{1,3})(\$?)(\d+)(?![\d(])/g, function (y, d1, c, d2, rr) { return d1 + c + d2 + (d2 ? rr : bump(rr)); }) + '</f>'; });
      return '<row r="' + bump(r) + '"' + a + rest;
    });
    xml = xml.replace(/<mergeCell ref="([A-Z]+)(\d+):([A-Z]+)(\d+)"\/>/g, function (x, c1, r1, c2, r2) { return '<mergeCell ref="' + c1 + bump(r1) + ':' + c2 + bump(r2) + '"/>'; });
    xml = xml.replace(/<dimension ref="([A-Z]+)(\d+):([A-Z]+)(\d+)"\/>/, function (x, c1, r1, c2, r2) { return '<dimension ref="' + c1 + r1 + ':' + c2 + bump(r2) + '"/>'; });
    return xml;
  }
  var dropCached = function (xml) { return xml.replace(/(<c [^>]*>)(<f[^>]*(?:\/>|>[^<]*<\/f>))<v>[^<]*<\/v>/g, '$1$2'); };

  async function build(JSZip, bytes, d) {
    var zip = await JSZip.loadAsync(bytes);
    var wb = await zip.file('xl/workbook.xml').async('string'), rels = await zip.file('xl/_rels/workbook.xml.rels').async('string');
    var sheetPath = function (name) {
      var m = wb.match(new RegExp('<sheet [^>]*name="' + name.replace(/'/g, '&apos;') + '"[^>]*r:id="([^"]+)"')) || wb.match(new RegExp('<sheet [^>]*name="' + name + '"[^>]*r:id="([^"]+)"'));
      if (!m) return null; var t = rels.match(new RegExp('Id="' + m[1] + '"[^>]*Target="([^"]+)"')) || rels.match(new RegExp('Target="([^"]+)"[^>]*Id="' + m[1] + '"'));
      return t ? 'xl/' + t[1].replace(/^\/?xl\//, '') : null;
    };
    var coverP = sheetPath("Sub's App for Payment") || 'xl/worksheets/sheet1.xml', sovP = sheetPath('SOV') || 'xl/worksheets/sheet2.xml';
    var cover = await zip.file(coverP).async('string'), sov = await zip.file(sovP).async('string');

    /* SOV: lines in rows 9..28; more than 20 -> insert rows above row 29 ("Insert additional rows here") */
    var lines = d.lines || [], FIRST = 9, LAST = 28, extra = Math.max(0, lines.length - (LAST - FIRST + 1));
    if (extra) {
      var tpl = sov.match(new RegExp('<row r="' + LAST + '"[^>]*>[\\s\\S]*?</row>'))[0];
      sov = shiftRows(sov, LAST + 1, extra);
      var add = '';
      for (var k = 1; k <= extra; k++) {
        var r = LAST + k;
        add += tpl.replace(/<row r="\d+"/, '<row r="' + r + '"').replace(/<c r="([A-Z]+)\d+"/g, '<c r="$1' + r + '"')
          .replace(/<c r="A\d+"([^>]*?)(?:\/>|>[\s\S]*?<\/c>)/, '<c r="A' + r + '"$1><v>' + (LAST - FIRST + 1 + k) + '</v></c>')
          .replace(/<c r="G\d+"([^>]*?)(?:\/>|>[\s\S]*?<\/c>)/, '<c r="G' + r + '"$1><f>D' + r + '+E' + r + '+F' + r + '</f></c>')
          .replace(/<c r="H\d+"([^>]*?)(?:\/>|>[\s\S]*?<\/c>)/, '<c r="H' + r + '"$1><f>IFERROR(G' + r + '/C' + r + ',0)</f></c>');
      }
      var lastRow = sov.match(new RegExp('<row r="' + LAST + '"[^>]*>[\\s\\S]*?</row>'))[0];
      sov = sov.replace(lastRow, lastRow + add);
    }
    var TOT = 30 + extra;
    for (var i = 0; i < Math.max(lines.length, LAST - FIRST + 1); i++) {
      var row = FIRST + i, l = lines[i];
      sov = setCell(sov, 'B' + row, l ? l.desc : null);
      ['C', 'D', 'E', 'F'].forEach(function (c, j) { sov = setCell(sov, c + row, l ? Number([l.scheduled, l.prev, l.this, l.stored][j]) || 0 : null); });
    }
    sov = dropCached(sov);

    /* cover: inputs only */
    var set = function (ref, v) { cover = setCell(cover, ref, v); };
    set('C10', d.sub); set('C11', d.project); set('I9', d.jobNo); set('I10', d.subNo); set('I11', d.costCode || ''); set('C12', d.pr != null ? Number(d.pr) : null); set('I12', d.periodEnd);
    set('J15', Number(d.original) || 0); set('J16', Number(d.cos) || 0); set('E16', d.coFrom || ''); set('G16', d.coTo || ''); set('J23', Number(d.previous) || 0);
    if (extra) cover = cover.replace(/SOV!(\$?[A-Z]+\$?)30(?!\d)/g, 'SOV!$1' + TOT);
    cover = dropCached(cover);
    zip.file(coverP, cover); zip.file(sovP, sov);

    /* recalculate on open: drop the calc chain, set fullCalcOnLoad, move print areas */
    if (zip.file('xl/calcChain.xml')) {
      zip.remove('xl/calcChain.xml');
      zip.file('xl/_rels/workbook.xml.rels', rels.replace(/<Relationship [^>]*Target="calcChain\.xml"[^>]*\/>/, ''));
      var ct = await zip.file('[Content_Types].xml').async('string');
      zip.file('[Content_Types].xml', ct.replace(/<Override [^>]*PartName="\/xl\/calcChain\.xml"[^>]*\/>/, ''));
    }
    wb = /<calcPr[^>]*fullCalcOnLoad/.test(wb) ? wb : /<calcPr/.test(wb) ? wb.replace(/<calcPr/, '<calcPr fullCalcOnLoad="1"') : wb.replace('</workbook>', '<calcPr fullCalcOnLoad="1"/></workbook>');
    if (extra) wb = wb.replace(/(<definedName [^>]*>[^<]*SOV!\$[A-Z]+\$\d+:\$[A-Z]+\$)(\d+)/g, function (x, a, r) { return +r >= 29 ? a + (+r + extra) : x; });
    zip.file('xl/workbook.xml', wb);
    return await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
  }


  /* Final lien waiver (1 Dec 2026): BH's "Subcontractor Conditional Final Lien Waiver.docx", as is. Each MERGEFIELD is replaced
     by its value in the field's own formatting; the amount box gets the final retainage; the mail-merge data link (a temp file
     on someone's PC, which makes Word ask about an SQL command) is dropped. The DATE field and the signature lines stay. */
  async function buildWaiver(JSZip, bytes, d) {
    var zip = await JSZip.loadAsync(bytes), V = d.fields || {};
    var names = Object.keys(zip.files).filter(function (n) { return /^word\/(document|header\d*|footer\d*)\.xml$/.test(n); });
    for (var k = 0; k < names.length; k++) {
      var x = await zip.file(names[k]).async('string');
      x = x.replace(/<w:r\b[^>]*>(?:<w:rPr>(?:(?!<\/w:rPr>)[\s\S])*<\/w:rPr>)?<w:fldChar w:fldCharType="begin"\/><\/w:r>((?:(?!w:fldCharType="begin")[\s\S])*?)<w:r\b[^>]*>(?:<w:rPr>(?:(?!<\/w:rPr>)[\s\S])*<\/w:rPr>)?<w:fldChar w:fldCharType="end"\/><\/w:r>/g, function (all, mid) {
        var m = mid.match(/<w:instrText[^>]*>\s*MERGEFIELD\s+"?([\w.]+)"?/); if (!m) return all;
        var name = m[1], val = Object.prototype.hasOwnProperty.call(V, name) ? V[name] : null; if (val == null) return all;
        var after = mid.split(/w:fldCharType="separate"\/><\/w:r>/)[1] || '', rp = (after.match(/<w:rPr>(?:(?!<\/w:rPr>)[\s\S])*<\/w:rPr>/) || mid.match(/<w:rPr>(?:(?!<\/w:rPr>)[\s\S])*<\/w:rPr>/) || [''])[0];
        return val === '' ? '' : '<w:r>' + rp + '<w:t xml:space="preserve">' + esc(val) + '</w:t></w:r>';
      });
      if (names[k] === 'word/document.xml' && d.amount != null) {
        var done = false;
        x = x.replace(/<w:sdt>((?:(?!<\/w:sdt>)[\s\S])*?)<\/w:sdt>/g, function (all) {
          if (done || !/Click or tap here to enter text|<w:showingPlcHdr\/>/.test(all)) return all; done = true;
          var rp = ((all.match(/<w:sdtContent>[\s\S]*?(<w:rPr>(?:(?!<\/w:rPr>)[\s\S])*<\/w:rPr>)/) || [, ''])[1]).replace(/<w:rStyle w:val="PlaceholderText"\/>/, '');
          return all.replace(/<w:showingPlcHdr\/>/, '').replace(/<w:sdtContent>[\s\S]*<\/w:sdtContent>/, '<w:sdtContent><w:r>' + rp + '<w:t xml:space="preserve">' + esc(d.amount) + '</w:t></w:r></w:sdtContent>');
        });
      }
      zip.file(names[k], x);
    }
    if (zip.file('word/settings.xml')) { var st = await zip.file('word/settings.xml').async('string'); zip.file('word/settings.xml', st.replace(/<w:mailMerge>[\s\S]*?<\/w:mailMerge>/, '')); }
    return await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
  }
  var api = { build: build, buildWaiver: buildWaiver, _setCell: setCell, _shiftRows: shiftRows };
  if (typeof module !== 'undefined' && module.exports) module.exports = api; else root.BHPayG = api;
})(this);
