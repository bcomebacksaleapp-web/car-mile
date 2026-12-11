/* Type B — builds the Car Mile workbook straight from the ORIGINAL form's XML (template-original.js):
   the sheet stays protected exactly like the original, every formula / comment / print setting is kept,
   and only the cells the original leaves unlocked (date, origin, '-', destination, km) plus the header
   (application date, name, car no) are written. Map sheets use the original layout (row 23.25 pt, scale 53%). */
(function (root) {
  const MAX_ROWS = 27, FIRST_ROW = 10;
  const EMU = 9525, ROW = Math.round(23.25 * 12700);                 // row height of the original Map sheet
  const COL_PX = [23, 135, 23, 135, 23, 23, 135, 23, 85, 135];         // A..J widths of the original Map sheet in px
  const COL_X = [0]; COL_PX.forEach(p => COL_X.push(COL_X[COL_X.length - 1] + p * EMU));
  const SLOT_X = [0, 1520000, 3010000, 4530000];                       // 4 pictures across A..I, like the original
  const IMG_W = 1200000;                                                // picture width (EMU)
  const PAGE_ROWS = 62;                                                 // rows that fit one A4 page at the original 53% scale
  const NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const WS_CT = 'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml';
  const COLS = 'ABCDEFGHIJKLMNOPQRSTUVWXYZ'.split('');

  const ymd = s => s.split('-').map(Number);
  const serial = s => { const [y, m, d] = ymd(s); return Math.round((Date.UTC(y, m - 1, d) - Date.UTC(1899, 11, 30)) / 86400000); };
  const esc = s => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  function b64ToBytes(b64) {
    if (typeof Buffer !== 'undefined') return Buffer.from(b64, 'base64');
    const bin = atob(b64), u = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) u[i] = bin.charCodeAt(i);
    return u;
  }
  const colOf = x => { for (let i = 0; i < COL_PX.length; i++) if (COL_X[i + 1] > x) return [i, x - COL_X[i]]; return [COL_PX.length, 0]; };

  // shared strings of the template; new texts are appended
  function makeSst(xml) {
    const items = xml.match(/<si>[\s\S]*?<\/si>/g) || [];
    const idx = new Map(items.map((x, i) => [(x.match(/<t[^>]*>([\s\S]*?)<\/t>/g) || []).map(t => t.replace(/<[^>]+>/g, '')).join(''), i]));
    return {
      id(t) { const k = esc(t); if (!idx.has(k)) { idx.set(k, items.length); items.push(`<si><t xml:space="preserve">${k}</t></si>`); } return idx.get(k); },
      xml() { return xml.replace(/<sst ([^>]*?)count="\d+" uniqueCount="\d+">[\s\S]*<\/sst>/, (m, a) => `<sst ${a}count="${items.length + 1000}" uniqueCount="${items.length}">${items.join('')}</sst>`); },
    };
  }

  // write one cell, keeping the cell's original style (and therefore its lock state)
  function setCell(xml, ref, val, sst) {
    const re = new RegExp(`<c r="${ref}"( [^>]*?)?(/>|>[\\s\\S]*?</c>)`);
    const m = xml.match(re); if (!m) return xml;
    const st = ((m[1] || '').match(/ s="\d+"/) || [''])[0];
    let c;
    if (val === null || val === undefined || val === '') c = `<c r="${ref}"${st}/>`;
    else if (typeof val === 'number') c = `<c r="${ref}"${st}><v>${val}</v></c>`;
    else if (val && val.f) c = `<c r="${ref}"${st}><f>${val.f}</f>${val.v !== undefined ? `<v>${val.v}</v>` : ''}</c>`;
    else c = `<c r="${ref}"${st} t="s"><v>${sst.id(val)}</v></c>`;
    return xml.slice(0, m.index) + c + xml.slice(m.index + m[0].length);
  }
  const formulaOf = (xml, ref) => { const m = xml.match(new RegExp(`<c r="${ref}"[^>]*><f>([^<]*)</f>`)); return m ? m[1] : null; };

  function formSheet(tpl, trips, settings, appDate, sst) {
    let x = tpl;
    x = setCell(x, 'AM1', serial(appDate), sst);
    x = setCell(x, 'AH5', settings.name || null, sst);
    x = setCell(x, 'AH6', settings.carNo || null, sst);
    const list = trips.slice(0, MAX_ROWS);
    for (let i = 0; i < MAX_ROWS; i++) {
      const r = FIRST_ROW + i, t = list[i];
      x = setCell(x, `A${r}`, t ? serial(t.date) : null, sst);
      x = setCell(x, `E${r}`, t ? t.origin : null, sst);
      x = setCell(x, `N${r}`, t ? '-' : null, sst);
      x = setCell(x, `O${r}`, t ? t.dest : null, sst);
      x = setCell(x, `X${r}`, t ? (Number(t.km) || 0) : null, sst);
    }
    // keep the original formulas; store their results too so viewers that do not recalculate (Protected View, phones) still show totals
    const km = Math.round(list.reduce((a, t) => a + (Number(t.km) || 0), 0) * 100) / 100;
    for (let i = 0; i < MAX_ROWS; i++) { const f = formulaOf(x, `AM${FIRST_ROW + i}`); if (f) x = setCell(x, `AM${FIRST_ROW + i}`, { f, v: 0 }, sst); }
    [['X37', km], ['AM37', 0]].forEach(([ref, v]) => { const f = formulaOf(x, ref); if (f) x = setCell(x, ref, { f, v }, sst); });
    const fab = formulaOf(x, 'AB43'); if (fab) { const k = Number((fab.match(/\*([\d.]+)$/) || [])[1]); x = setCell(x, 'AB43', { f: fab, v: isFinite(k) ? km * k : undefined }, sst); }
    return x;
  }

  // Map sheet in the original layout: two days per band (left A..D, right F..I), date + numbered routes, then the pictures
  function mapSheet(tpl, trips, imgs, sst, media, phImg) {
    const days = {}; trips.forEach(t => (days[t.date] = days[t.date] || []).push(t));
    const keys = Object.keys(days).sort();
    const rows = {}, merges = [], anchors = [], breaks = [];
    let r = 1, pageStart = 1;
    for (let i = 0; i < keys.length; i += 2) {
      const pair = keys.slice(i, i + 2);
      const legs = Math.max(...pair.map(d => days[d].length));
      const imgRowsPerLine = Math.max(...pair.map(d => days[d].map(t => { const im = imgs[t.id]; return Math.ceil((IMG_W * ((im && im.w) ? im.h / im.w : 2.17)) / ROW) + 1; })).flat());
      const lines = Math.max(...pair.map(d => Math.ceil(days[d].length / 2)));
      const band = 1 + legs + lines * imgRowsPerLine + 1;
      if (r > pageStart && r - pageStart + band > PAGE_ROWS) { breaks.push(r - 1); pageStart = r; }
      const cells = {};
      pair.forEach((d, k) => {
        const c0 = k ? 5 : 0;                                         // column index of A or F
        cells[`${COLS[c0]}${r}`] = { v: serial(d) }; merges.push(`${COLS[c0]}${r}:${COLS[c0 + 1]}${r}`);
        days[d].forEach((t, j) => {
          const rr = r + 1 + j;
          cells[`${COLS[c0]}${rr}`] = { v: j + 1 }; cells[`${COLS[c0 + 1]}${rr}`] = { s: t.origin }; cells[`${COLS[c0 + 2]}${rr}`] = { s: '-' }; cells[`${COLS[c0 + 3]}${rr}`] = { s: t.dest };
          const im = imgs[t.id], ratio = (im && im.w) ? im.h / im.w : 2.17, cy = Math.round(IMG_W * ratio);
          const x0 = SLOT_X[k * 2 + (j % 2)], y0 = (r + legs + Math.floor(j / 2) * imgRowsPerLine) * ROW + 40000;
          const name = media.add(im ? im.data.split(',')[1] : phImg(j));
          const [fc, fo] = colOf(x0), [tc, to] = colOf(x0 + IMG_W);
          anchors.push({ name, fc, fo, fr: Math.floor(y0 / ROW), fro: y0 % ROW, tc, to, tr: Math.floor((y0 + cy) / ROW), tro: (y0 + cy) % ROW, x0, y0, cy });
        });
      });
      for (let k = 0; k < band; k++) rows[r + k] = { cells, head: k === 0, leg: k > 0 && k <= legs };
      r += band;
    }
    const last = Math.max(r - 1, 10);
    let sd = '<sheetData>';
    for (let rr = 1; rr <= last; rr++) {
      const info = rows[rr] || { cells: {} }, cells = info.cells;
      sd += `<row r="${rr}" spans="1:26" s="${info.leg ? 90 : 86}" customFormat="1" ht="23.25" customHeight="1" x14ac:dyDescent="0.25">`;
      for (const c of COLS) {
        const st = info.head ? ({ A: 222, F: 222, B: 223, G: 223, C: 83, H: 83 }[c] || 84) : info.leg ? ('AF'.includes(c) ? 87 : 'CH'.includes(c) ? 89 : 88) : ('AC'.includes(c) ? 83 : 84);
        const v = cells[`${c}${rr}`];
        sd += !v ? `<c r="${c}${rr}" s="${st}"/>` : v.s !== undefined ? `<c r="${c}${rr}" s="${st}" t="s"><v>${sst.id(v.s)}</v></c>` : `<c r="${c}${rr}" s="${st}"><v>${v.v}</v></c>`;
      }
      sd += '</row>';
    }
    sd += '</sheetData>';
    let x = tpl.replace(/<sheetData\/>|<sheetData>[\s\S]*<\/sheetData>/, sd).replace(/<dimension ref="[^"]*"\/>/, `<dimension ref="A1:Z${last}"/>`);
    if (merges.length) x = x.replace('</sheetData>', `</sheetData><mergeCells count="${merges.length}">${merges.map(m => `<mergeCell ref="${m}"/>`).join('')}</mergeCells>`);
    const brk = breaks.length ? `<rowBreaks count="${breaks.length}" manualBreakCount="${breaks.length}">${breaks.map(b => `<brk id="${b}" max="16383" man="1"/>`).join('')}</rowBreaks>` : '';
    x = x.replace(/(<pageSetup[^>]*\/>)/, `$1${brk}`).replace('</worksheet>', '<drawing r:id="rIdDrw"/></worksheet>');
    return { xml: x, last, anchors };
  }

  function drawingXml(anchors) {
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">' +
      anchors.map((a, i) => `<xdr:twoCellAnchor editAs="oneCell"><xdr:from><xdr:col>${a.fc}</xdr:col><xdr:colOff>${a.fo}</xdr:colOff><xdr:row>${a.fr}</xdr:row><xdr:rowOff>${a.fro}</xdr:rowOff></xdr:from><xdr:to><xdr:col>${a.tc}</xdr:col><xdr:colOff>${a.to}</xdr:colOff><xdr:row>${a.tr}</xdr:row><xdr:rowOff>${a.tro}</xdr:rowOff></xdr:to><xdr:pic><xdr:nvPicPr><xdr:cNvPr id="${i + 2}" name="Picture ${i + 1}"/><xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr><xdr:blipFill><a:blip xmlns:r="${NS}" r:embed="rId${i + 1}"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr><a:xfrm><a:off x="${a.x0}" y="${a.y0}"/><a:ext cx="${IMG_W}" cy="${a.cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic><xdr:clientData/></xdr:twoCellAnchor>`).join('') + '</xdr:wsDr>';
  }
  const relsXml = list => '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + list.map(([id, type, target]) => `<Relationship Id="${id}" Type="${NS}/${type}" Target="${target}"/>`).join('') + '</Relationships>';

  /** same inputs/outputs as CarMileXlsx.build — periods oldest -> newest */
  async function build({ templateB64, periods, imgs, settings, appDate, periodName, phImgs }) {
    const JS = root.JSZip || require('jszip');
    const zip = await JS.loadAsync(b64ToBytes(templateB64));
    const rd = n => zip.file(n).async('string');
    const [tForm, tMap, tFormRels, tMapRels, sstXml, vml, comments, wbXml, ctXml] = await Promise.all(['xl/worksheets/sheet1.xml', 'xl/worksheets/sheet2.xml', 'xl/worksheets/_rels/sheet1.xml.rels', 'xl/worksheets/_rels/sheet2.xml.rels', 'xl/sharedStrings.xml', 'xl/drawings/vmlDrawing1.vml', 'xl/comments1.xml', 'xl/workbook.xml', '[Content_Types].xml'].map(rd));
    const [ps1, ps2] = await Promise.all(['xl/printerSettings/printerSettings1.bin', 'xl/printerSettings/printerSettings2.bin'].map(n => zip.file(n).async('uint8array')));
    const relId = (rels, type) => (rels.match(new RegExp(`Id="(rId\\d+)"[^>]*/${type}"`)) || [])[1];
    const fId = { ps: relId(tFormRels, 'printerSettings'), vml: relId(tFormRels, 'vmlDrawing'), com: relId(tFormRels, 'comments') }, mPs = relId(tMapRels, 'printerSettings');
    const sst = makeSst(sstXml);
    let nMedia = 0; const media = { add(b64) { nMedia++; const n = `image${nMedia}.jpeg`; zip.file(`xl/media/${n}`, b64, { base64: true }); return n; } };
    const phImg = j => phImgs[Math.min(j, phImgs.length - 1)];
    const sheets = [], defs = [], over = [];
    const used = new Set();
    let sh = 0;
    periods.forEach((p, i) => {
      let nm = periodName(p), k = 2; while (used.has(nm.toLowerCase())) nm = `${periodName(p)} (${k++})`; used.add(nm.toLowerCase());
      const trips = p.trips.slice().sort((a, b) => a.date.localeCompare(b.date) || (a.order || 0) - (b.order || 0));
      // form sheet
      sh++; const fs = sh;
      zip.file(`xl/worksheets/sheet${fs}.xml`, formSheet(tForm, trips, settings, appDate, sst).replace(/ tabSelected="1"/, i === periods.length - 1 ? ' tabSelected="1"' : ''));
      zip.file(`xl/worksheets/_rels/sheet${fs}.xml.rels`, relsXml([[fId.ps, 'printerSettings', `../printerSettings/printerSettings${fs}.bin`], [fId.vml, 'vmlDrawing', `../drawings/vmlDrawing${fs}.vml`], [fId.com, 'comments', `../comments${fs}.xml`]]));
      zip.file(`xl/printerSettings/printerSettings${fs}.bin`, ps1);
      zip.file(`xl/comments${fs}.xml`, comments);
      zip.file(`xl/drawings/vmlDrawing${fs}.vml`, vml.replace(/o:idmap v:ext="edit" data="\d+"/, `o:idmap v:ext="edit" data="${fs}"`).replace(/_x0000_s\d+/g, `_x0000_s${fs * 1024 + 1}`));
      over.push(`/xl/worksheets/sheet${fs}.xml|${WS_CT}`, `/xl/comments${fs}.xml|application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml`);
      sheets.push(`<sheet name="${esc(nm.slice(0, 31))}" sheetId="${fs}" r:id="rIdS${fs}"/>`);
      // map sheet
      sh++; const ms = sh;
      const m = mapSheet(tMap, trips, imgs, sst, media, phImg);
      zip.file(`xl/worksheets/sheet${ms}.xml`, m.xml);
      zip.file(`xl/worksheets/_rels/sheet${ms}.xml.rels`, relsXml([[mPs, 'printerSettings', `../printerSettings/printerSettings${ms}.bin`], ['rIdDrw', 'drawing', `../drawings/drawing${ms}.xml`]]));
      zip.file(`xl/printerSettings/printerSettings${ms}.bin`, ps2);
      zip.file(`xl/drawings/drawing${ms}.xml`, drawingXml(m.anchors));
      zip.file(`xl/drawings/_rels/drawing${ms}.xml.rels`, relsXml(m.anchors.map((a, j) => [`rId${j + 1}`, 'image', `../media/${a.name}`])));
      over.push(`/xl/worksheets/sheet${ms}.xml|${WS_CT}`, `/xl/drawings/drawing${ms}.xml|application/vnd.openxmlformats-officedocument.drawing+xml`);
      const mname = `Map ${p.no}`.slice(0, 31);
      sheets.push(`<sheet name="${esc(mname)}" sheetId="${ms}" r:id="rIdS${ms}"/>`);
      defs.push(`<definedName name="_xlnm.Print_Area" localSheetId="${ms - 1}">'${esc(mname)}'!$A$1:$I$${m.last}</definedName>`);
    });
    zip.file('xl/sharedStrings.xml', sst.xml());
    let wb = wbXml.replace(/<sheets>[\s\S]*?<\/sheets>/, `<sheets>${sheets.join('')}</sheets>${defs.length ? `<definedNames>${defs.join('')}</definedNames>` : ''}`)
      .replace(/activeTab="\d+"/, `activeTab="${Math.max(sh - 2, 0)}"`).replace(/<calcPr [^>]*\/>/, '<calcPr calcId="191029" fullCalcOnLoad="1"/>');
    zip.file('xl/workbook.xml', wb);
    const wbRels = relsXml([...Array.from({ length: sh }, (_, j) => [`rIdS${j + 1}`, 'worksheet', `worksheets/sheet${j + 1}.xml`]), ['rIdT', 'theme', 'theme/theme1.xml'], ['rIdY', 'styles', 'styles.xml'], ['rIdX', 'sharedStrings', 'sharedStrings.xml']]);
    zip.file('xl/_rels/workbook.xml.rels', wbRels);
    const ct = ctXml.replace(/<Override PartName="\/xl\/(worksheets\/sheet\d+|comments\d+|drawings\/drawing\d+)\.xml"[^>]*\/>/g, '')
      .replace('</Types>', over.map(o => { const [p, t] = o.split('|'); return `<Override PartName="${p}" ContentType="${t}"/>`; }).join('') + '</Types>');
    zip.file('[Content_Types].xml', ct.includes('Extension="jpeg"') ? ct : ct.replace('<Default Extension="xml"', '<Default Extension="jpeg" ContentType="image/jpeg"/><Default Extension="xml"'));
    return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
  }

  const api = { build, MAX_ROWS };
  if (typeof module !== 'undefined' && module.exports) module.exports = api; else root.CarMileXlsxOriginal = api;
})(typeof window !== 'undefined' ? window : globalThis);
