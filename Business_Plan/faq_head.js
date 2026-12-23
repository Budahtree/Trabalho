const fs = require('fs');
const { Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, WidthType, ShadingType, AlignmentType, HeadingLevel, LevelFormat, ImageRun, PageBreak, Footer, Header, PageNumber, BorderStyle, TableOfContents, VerticalAlign } = require('docx');
const M = require('./model_js.json'); const B = M.base; const Y = M.Y;
const S = require('./stress.json'); const SC = S.cap, SF = S.fix;
const DK = '33402B', TERRA = 'A9573A', OLIVE = '7D8C4E', LT = 'F1EFEA', GRID = 'D9D4CA', GREY = '5E6B73';
const nf = (v, d = 0) => (v < 0 ? '−' : '') + Math.abs(v).toFixed(d).replace('.', ',').replace(/\B(?=(\d{3})+(?!\d))/g, ' ');
const eur = v => nf(Math.round(v)) + ' €';
const mE = (v, d = 2) => nf(v / 1e6, d) + ' M€';
const kE = v => nf(v / 1000);
const pct = (v, d = 1) => nf(v * 100, d) + '%';
const xx = v => nf(v, 2) + 'x';
const FONT = 'Calibri', HFONT = 'Cambria';

const run = (t, o = {}) => new TextRun({ text: t, font: FONT, size: 22, ...o });
// rich: array of strings or [text, {bold..}]
const P = (content, o = {}) => new Paragraph({ spacing: { after: 120, line: 288 }, alignment: AlignmentType.JUSTIFIED, ...o,
  children: (Array.isArray(content) ? content : [content]).map(c => typeof c === 'string' ? run(c) : run(c[0], c[1])) });
const BUL = (content, lvl = 0) => new Paragraph({ numbering: { reference: 'bul', level: lvl }, spacing: { after: 80, line: 276 }, alignment: AlignmentType.JUSTIFIED,
  children: (Array.isArray(content) ? content : [content]).map(c => typeof c === 'string' ? run(c) : run(c[0], c[1])) });
const H1 = t => new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun({ text: t })] });
const H2 = t => new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun({ text: t })] });
const NOTE = t => new Paragraph({ spacing: { before: 40, after: 160 }, children: [run(t, { size: 18, color: GREY, italics: true })] });
const BR = () => new Paragraph({ children: [new PageBreak()] });
const IMG = (f, w, h) => new Paragraph({ keepNext: true, alignment: AlignmentType.CENTER, spacing: { before: 120, after: 60 }, children: [new ImageRun({ type: 'png', data: fs.readFileSync(f), transformation: { width: w, height: h } })] });
const TW = 9026; // A4 text width with 1" margins
const border = { style: BorderStyle.SINGLE, size: 4, color: GRID };
const borders = { top: border, bottom: border, left: border, right: border };
function TBL(rows, widths, o = {}) {
  const tot = widths.reduce((a, b) => a + b, 0);
  return new Table({ width: { size: tot, type: WidthType.DXA }, columnWidths: widths,
    rows: rows.map((r, ri) => {
      const hdr = ri === 0; const strong = r._b; const hi = r._h;
      return new TableRow({ tableHeader: hdr, cantSplit: true, children: r.map((c, ci) => new TableCell({ width: { size: widths[ci], type: WidthType.DXA }, borders,
        verticalAlign: VerticalAlign.CENTER,
        shading: { type: ShadingType.CLEAR, color: 'auto', fill: hdr ? DK : hi ? 'F6E6DE' : strong ? LT : 'FFFFFF' },
        margins: { top: 50, bottom: 50, left: 90, right: 90 },
        children: [new Paragraph({ keepNext: ri < rows.length - 1, keepLines: true, alignment: ci && !(o.leftCols || []).includes(ci) ? AlignmentType.RIGHT : AlignmentType.LEFT,
          children: [run(String(c), { size: o.size || 19, bold: hdr || !!strong, color: hdr ? 'FFFFFF' : '262A22' })] })] })) });
    }) });
}
const R = (a, b) => { a._b = b; return a; };
const HI = a => { a._h = 1; return a; };
function CALLOUT(title, lines) {
  return new Table({ width: { size: TW, type: WidthType.DXA }, columnWidths: [TW], rows: [new TableRow({ children: [new TableCell({ width: { size: TW, type: WidthType.DXA },
    borders: { top: { style: BorderStyle.SINGLE, size: 18, color: TERRA }, bottom: border, left: border, right: border },
    shading: { type: ShadingType.CLEAR, color: 'auto', fill: LT }, margins: { top: 120, bottom: 120, left: 180, right: 180 },
    children: [new Paragraph({ spacing: { after: 80 }, children: [run(title, { bold: true, color: TERRA, size: 23 })] }),
      ...lines.map(l => new Paragraph({ numbering: { reference: 'bul', level: 0 }, spacing: { after: 60, line: 276 }, children: (Array.isArray(l) ? l : [l]).map(c => typeof c === 'string' ? run(c, { size: 21 }) : run(c[0], { size: 21, ...c[1] })) }))] })] })] });
}
const SP = () => new Paragraph({ spacing: { after: 80 }, children: [] });

// ---------- números
const rev = B.rev, eb = B.ebitda, ds = B.dscr;
const al = M.rev_aloj.map((a, i) => a - M.vent_pa[i] - M.vent_j[i]); const pac = M.vent_pa.map((p, i) => p + M.vent_j[i]); const co = rev.map((r, i) => r - M.rev_aloj[i]);
const dsr = ds.slice(2).filter(d => d); const dmin = Math.min(...dsr), dmax = Math.max(...ds.slice(2, 13)), davg = dsr.reduce((a, b) => a + b, 0) / dsr.length;
const d0836 = ds.slice(2, 10); const dmin36 = Math.min(...d0836);
const nd = Y.map((y, i) => (B.divida[i] - B.caixa[i]) / eb[i]);
const dscr37x = (eb[10] - B.imp[10]) / B.serv_div[10];
const EQ = 2870000 + 4500000 + 683546.69, LAND = 1563921, NB_OLD = 2362573.5, NEWF = 8598955.36, SRC = 10592707.13, TOTUSE = SRC + NEWF;
const EXPO = NEWF + NB_OLD;
const rn = M.rn; const adr = M.rev_aloj.map((a, i) => a / rn[i]); const adrl = al.map((a, i) => a / rn[i]);
const BEV = 1 - SC.be_val0, BED = 1 - SC.be_dscr1, BEC = 1 - SC.be_cash0, BECF = 1 - SF.be_cash0;
const TODAY = 'dezembro de 2026';

