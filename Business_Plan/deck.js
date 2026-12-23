const pptxgen = require('pptxgenjs');
const { applyTheme } = require('/root/.claude/skills/synced/41766a7d-dd65-4b63-a492-446fcba59376_b9d4fea9-fd84-48d8-bf1d-4da11d5371b6/pptx/scripts/apply_theme.js');
const M = require('./model_js.json'); const B = M.base; const Y = M.Y;
const THEME = { name: 'Vale do Tempo', headFontFace: 'Cambria', bodyFontFace: 'Calibri',
  colors: { dk1: '262A22', lt1: 'FFFFFF', dk2: '33402B', lt2: 'F1EFEA', accent1: 'A9573A', accent2: '7D8C4E', accent3: 'C9B48A', accent4: '5E6B73', accent5: 'D98E5F', accent6: '9AA67A', hlink: 'A9573A', folHlink: '7D8C4E' } };
const H = { dk: '33402B', terra: 'A9573A', olive: '7D8C4E', stone: 'C9B48A', grey: '5E6B73', lt2: 'F1EFEA', grid: 'E2DED6', text: '262A22' };
const pres = new pptxgen(); pres.layout = 'LAYOUT_WIDE';
pres.theme = { headFontFace: THEME.headFontFace, bodyFontFace: THEME.bodyFontFace };
pres.title = 'Plano de Negócio - Hotel Vale do Tempo'; pres.author = 'Valeandro, Lda';
const C = pres.SchemeColor;
const nf = (v, d = 0) => (v < 0 ? '-' : '') + Math.abs(v).toFixed(d).replace('.', ',').replace(/\B(?=(\d{3})+(?!\d))/g, ' ');
const eur = v => nf(Math.round(v)) + ' €';
const mE = (v, d = 2) => nf(v / 1e6, d) + ' M€';
const kE = v => nf(v / 1000) ;
const pct = (v, d = 1) => nf(v * 100, d) + '%';

pres.defineSlideMaster({ title: 'CAPA', background: { color: H.dk }, objects: [],
  placeholders: [] });
pres.defineSlideMaster({ title: 'CONTEUDO', background: { color: 'FFFFFF' }, margin: [0.5, 0.6, 0.6, 0.6],
  objects: [ { text: { text: 'Hotel Vale do Tempo  |  Plano de Negócio  |  dezembro 2026', options: { x: 0.6, y: 7.05, w: 8, h: 0.3, fontSize: 10, color: C.text2, isTextBox: true } } } ],
  slideNumber: { x: 12.2, y: 7.05, w: 0.6, h: 0.3, fontSize: 10, color: C.text2 },
  placeholders: [] });
// title helper on content layout (placeholder defined via objects not supported for fill -> use defineSlideMaster placeholder)
pres.defineSlideMaster({ title: 'TIT', background: { color: 'FFFFFF' },
  objects: [ { placeholder: { options: { name: 'title', type: 'title', x: 0.6, y: 0.35, w: 12.1, h: 0.8, fontSize: 30, bold: true, color: C.text2, fontFace: 'Cambria', valign: 'middle', align: 'left', margin: 0 }, text: '' } },
             { placeholder: { options: { name: 'sub', type: 'body', x: 0.6, y: 1.12, w: 12.1, h: 0.45, fontSize: 15, color: C.accent1, margin: 0, italic: true, align: 'left' }, text: '' } },
             { text: { text: 'Hotel Vale do Tempo  |  Plano de Negócio  |  dezembro 2026', options: { x: 0.6, y: 7.05, w: 8, h: 0.3, fontSize: 10, color: C.accent4, isTextBox: true, margin: 0 } } } ],
  slideNumber: { x: 12.2, y: 7.05, w: 0.6, h: 0.3, fontSize: 10, color: C.accent4 } });

let sec = '';
function slide(title, sub) { const s = pres.addSlide({ masterName: 'TIT', sectionTitle: sec }); s.addText(title, { placeholder: 'title' }); if (sub) s.addText(sub, { placeholder: 'sub' }); return s; }
function card(s, x, y, w, h, big, label, opt = {}) {
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w, h, rectRadius: 0.08, fill: { color: opt.fill || C.background2 }, line: { color: opt.fill || C.background2 }, objectName: 'card' });
  s.addText(big, { x: x + 0.2, y: y + 0.15, w: w - 0.4, h: h * 0.52, fontSize: opt.bigSize || 28, bold: true, color: opt.bigColor || C.accent1, fontFace: 'Cambria', valign: 'bottom', margin: 0, isTextBox: true });
  s.addText(label, { x: x + 0.2, y: y + 0.15 + h * 0.52, w: w - 0.4, h: h * 0.42 - 0.15, fontSize: opt.lblSize || 13, color: opt.lblColor || C.text1, valign: 'top', margin: 0, isTextBox: true });
}
function table(s, rows, o) {
  const hdr = rows[0].map((t, i) => ({ text: t, options: { bold: true, color: 'FFFFFF', fill: { color: H.dk }, align: i ? 'right' : 'left' } }));
  const body = rows.slice(1).map(r => {
    const strong = r._b; return r.map((t, i) => ({ text: t, options: { bold: !!strong, fill: { color: strong ? H.lt2 : 'FFFFFF' }, align: i ? 'right' : 'left', color: H.text } }));
  });
  s.addTable([hdr, ...body], Object.assign({ fontSize: 12, fontFace: 'Calibri', border: { type: 'solid', pt: 0.5, color: H.grid }, margin: [3, 6, 3, 6], rowH: 0.3 }, o));
}
const R = (arr, b) => { arr._b = b; return arr; };
const chartBase = (title) => ({ showTitle: !!title, title, titleFontFace: '+mn-lt', titleFontSize: 13, titleColor: H.text,
  catAxisLabelFontFace: '+mn-lt', valAxisLabelFontFace: '+mn-lt', catAxisLabelFontSize: 11, valAxisLabelFontSize: 10,
  catAxisLabelColor: H.grey, valAxisLabelColor: H.grey, valGridLine: { color: H.grid, size: 0.5 }, catGridLine: { style: 'none' },
  legendFontFace: '+mn-lt', legendFontSize: 11, legendColor: H.text, dataLabelFontFace: '+mn-lt', dataLabelFontSize: 10, dataLabelColor: H.text });

// ---------- 1 Capa
const BED = Math.abs(1 - M.be) < 0.02 ? 1 : 0;
const BE_TXT = M.be < 1 ? 'só se anula com receitas ' + pct(1 - M.be, BED) + ' abaixo do previsto' : 'só fica positivo com receitas ' + pct(M.be - 1, BED) + ' acima do previsto';
pres.addSection({ title: 'Abertura' }); sec = 'Abertura';
{ const s = pres.addSlide({ masterName: 'CAPA', sectionTitle: sec });
  s.addText('PLANO DE NEGÓCIO', { x: 0.8, y: 1.6, w: 11, h: 0.5, fontSize: 18, color: C.accent3, charSpacing: 6, isTextBox: true, margin: 0 });
  s.addText('Hotel Vale do Tempo', { x: 0.8, y: 2.15, w: 11, h: 1.2, fontSize: 54, bold: true, color: 'FFFFFF', fontFace: 'Cambria', isTextBox: true, margin: 0 });
  s.addText('Turismo em espaço rural de 5 estrelas  ·  Vale de Pegas, Paderne, Albufeira', { x: 0.8, y: 3.35, w: 11, h: 0.5, fontSize: 18, color: 'FFFFFF', isTextBox: true, margin: 0 });
  s.addText('Atualização do plano de 27/04/2026 com o investimento real da obra e pedido de financiamento ao Novo Banco', { x: 0.8, y: 4.4, w: 8.5, h: 0.8, fontSize: 15, italic: true, color: C.accent3, isTextBox: true, margin: 0 });
  s.addText('Valeandro, Lda  ·  dezembro de 2026', { x: 0.8, y: 6.3, w: 8, h: 0.4, fontSize: 14, color: 'FFFFFF', isTextBox: true, margin: 0 });
}
// ---------- 2 Sumário executivo
{ const s = slide('Sumário executivo', 'Um hotel de 43 quartos que abre em maio de 2027, com 49% do custo já pago');
  const cw = 2.85, gap = 0.27, y1 = 1.85;
  card(s, 0.6, y1, cw, 1.55, mE(18771662), 'Custo total do projeto (obra + pré-abertura, s/IVA)');
  card(s, 0.6 + (cw + gap), y1, cw, 1.55, mE(10592707), 'Fontes já realizadas ou contratadas');
  card(s, 0.6 + 2 * (cw + gap), y1, cw, 1.55, mE(8598955), 'Novo financiamento pedido ao Novo Banco', { fill: C.accent1, bigColor: 'FFFFFF', lblColor: 'FFFFFF' });
  card(s, 0.6 + 3 * (cw + gap), y1, cw, 1.55, mE(10961529), 'Exposição total prevista ao Novo Banco');
  const y2 = 3.7;
  card(s, 0.6, y2, cw, 1.55, 'maio 2027', 'Abertura prevista');
  card(s, 0.6 + (cw + gap), y2, cw, 1.55, mE(B.rev[5]), 'Volume de negócios no ano cruzeiro (2032)');
  card(s, 0.6 + 2 * (cw + gap), y2, cw, 1.55, mE(B.ebitda[5]), 'EBITDA no ano cruzeiro (' + pct(B.ebitda[5] / B.rev[5], 0) + ' do VN)');
  card(s, 0.6 + 3 * (cw + gap), y2, cw, 1.55, nf(Math.min(...B.dscr.slice(2, 10)), 2) + 'x – ' + nf(Math.max(...B.dscr.slice(2, 10)), 2) + 'x', 'Cobertura do serviço da dívida 2029-2036 (DSCR)');
  s.addText([
    { text: 'Investimento atualizado: ', options: { bold: true } }, { text: 'a obra e o mobiliário passam de 11,2 M€ (plano de abril, sem terreno) para 16,48 M€, e a pré-abertura (2,3 M€) entra no custo do projeto.', options: { breakLine: true } },
    { text: 'Leitura: ', options: { bold: true } }, { text: 'com preços por noite 18% acima do plano de abril (pequeno-almoço e jantar incluídos no preço do quarto), gastos com pessoal limitados a 33% das receitas a partir de 2028, fees de gestão (2% das receitas até 2031 e 5,5% depois) e a mesma ocupação, o VAL é de ' + mE(B.val) + ' (TIR de ' + pct(B.tir, 1) + ' para um WACC de 7,5%) e ' + BE_TXT + '. O DSCR varia entre ' + nf(Math.min(...B.dscr.slice(2)), 2) + 'x e ' + nf(Math.max(...B.dscr.slice(2, 13)), 2) + 'x a partir de 2029.' } ],
    { x: 0.6, y: 5.5, w: 12.1, h: 1.3, fontSize: 14, color: C.text1, isTextBox: true, margin: 0, paraSpaceAfter: 6, valign: 'top' });
}
// ---------- 3 Projeto e empresa
pres.addSection({ title: 'Projeto' }); sec = 'Projeto';
{ const s = slide('O projeto e a empresa', 'Hotel rural de 5 estrelas no Barrocal Algarvio, promovido pela Valeandro desde 2011');
  const items = [['43 quartos', '39 duplos e 4 suites'], ['61 520 m²', 'Área da propriedade'], ['3 998 m²', 'Área de construção'], ['A2 a minutos', 'Junto a Paderne, concelho de Albufeira']];
  items.forEach((it, i) => card(s, 0.6 + (i % 2) * 3.05, 1.85 + Math.floor(i / 2) * 1.75, 2.85, 1.55, it[0], it[1], { bigSize: 26 }));
  s.addText([
    { text: 'Conceito', options: { bold: true, color: C.accent1, fontSize: 16, breakLine: true } },
    { text: 'Edifício principal com áreas comuns e parte do alojamento, mais unidades independentes, sobre ruínas existentes. Restaurante, bar, eventos e wellness.', options: { breakLine: true } },
    { text: ' ', options: { fontSize: 6, breakLine: true } },
    { text: 'Promotor', options: { bold: true, color: C.accent1, fontSize: 16, breakLine: true } },
    { text: 'Valeandro, Lda (NIF 509 939 180), sociedade por quotas com capital de 50 000 €. CAE 55106 (hotelaria rural).', options: { breakLine: true } },
    { text: ' ', options: { fontSize: 6, breakLine: true } },
    { text: 'Sócios', options: { bold: true, color: C.accent1, fontSize: 16, breakLine: true } },
    { text: 'Alísios II - Imobiliária e Turismo, S.A. (52%) e José Carlos Gomes Leandro (48%). O grupo explora o Hotel Alísios, em Albufeira.' } ],
    { x: 7.0, y: 1.85, w: 5.7, h: 4.9, fontSize: 14, color: C.text1, isTextBox: true, margin: 0, valign: 'top' });
}
// ---------- 4 Ponto de situação da obra
{ const s = slide('Ponto de situação da obra', 'Adjudicados 14,8 M€ (90% do CAPEX previsto); 9,3 M€ já pagos');
  s.addChart(pres.charts.BAR, [{ name: 'Valor', labels: ['Pago', 'Adjudicado por pagar', 'Por adjudicar (estimativa)'], values: [9264287 / 1e6, 5502090 / 1e6, 1713622 / 1e6] }],
    Object.assign(chartBase('Investimento da obra, s/IVA (M€)'), { x: 0.6, y: 1.75, w: 6.6, h: 4.9, barDir: 'bar', chartColors: [H.olive, H.terra, H.stone], invertedColors: [H.olive, H.terra, H.stone], showValue: true, dataLabelPosition: 'outEnd', dataLabelFormatCode: '#,##0.00', valAxisHidden: true, valGridLine: { style: 'none' }, showLegend: false, catAxisLabelFontSize: 12 }));
  table(s, [['Indicador (22/12/2026)', 'Valor'],
    ['Investimento adjudicado (s/IVA)', eur(14766377)], ['Pago (s/IVA)', eur(9264287)], ['Ainda por adjudicar (estimativa)', eur(1713622)],
    R(['Investimento total previsto (CAPEX)', eur(16480000)], 1), ['Faturado (c/IVA)', eur(11366560)], ['Pago (c/IVA)', eur(9674694)], ['Retenções de garantia retidas', eur(416121)]],
    { x: 7.6, y: 1.85, w: 5.1, colW: [3.2, 1.9] });
  s.addText('Empreiteiro geral: Oreco. Faturas, autos e TEC conciliados com o mapa de pagamentos da responsável financeira.', { x: 7.6, y: 4.6, w: 5.1, h: 0.9, fontSize: 12, color: C.accent4, isTextBox: true, margin: 0, valign: 'top' });
}
// ---------- 5 Custo total
pres.addSection({ title: 'Investimento e financiamento' }); sec = 'Investimento e financiamento';
{ const s = slide('Custo total do projeto: 18,8 M€', 'A obra e a pré-abertura ficam dentro dos tetos de 16,5 M€ e 2,3 M€');
  table(s, [['Rubrica (s/IVA)', 'Valor', '%'],
    ['Construção - obra civil', eur(14768419), pct(14768419 / 18771662)], ['FF&E - mobiliário e equipamento', eur(1184732), pct(1184732 / 18771662)],
    ['Projeto, arquitetura e especialidades', eur(316052), pct(316052 / 18771662)], ['Taxas e licenças', eur(67042), pct(67042 / 18771662)],
    ['Outros por adjudicar', eur(143755), pct(143755 / 18771662)], R(['Subtotal obra (CAPEX)', eur(16480000), pct(16480000 / 18771662)], 1),
    ['Pré-abertura (pessoal, marketing, sistemas, OS&E...)', eur(2291662), pct(2291662 / 18771662)],
    R(['Custo total do projeto', eur(18771662), '100%'], 1), ['Terreno e prédios (entrada em espécie, plano de abril)', eur(1563921), '–']],
    { x: 0.6, y: 1.85, w: 7.3, colW: [4.4, 1.9, 1.0] });
  s.addChart(pres.charts.BAR, [{ name: 'Abril 2026', labels: ['Obra + mobiliário', 'Pré-abertura'], values: [11.245, 0] }, { name: 'Dezembro 2026', labels: ['Obra + mobiliário', 'Pré-abertura'], values: [16.48, 2.292] }],
    Object.assign(chartBase('Plano de abril vs atual (M€, sem terreno)'), { x: 8.3, y: 1.75, w: 4.5, h: 4.3, barDir: 'col', chartColors: [H.stone, H.terra], showValue: true, dataLabelPosition: 'outEnd', dataLabelFormatCode: '#,##0.00', valAxisHidden: true, valGridLine: { style: 'none' }, showLegend: true, legendPos: 'b' }));
  s.addText('Plano de abril: 12,81 M€ incluindo 1,56 M€ de terreno; a pré-abertura não estava considerada.', { x: 8.3, y: 6.1, w: 4.5, h: 0.7, fontSize: 11, color: C.accent4, isTextBox: true, margin: 0, valign: 'top' });
}
// ---------- 6 Pré-abertura
{ const s = slide('Pré-abertura: 2,29 M€ até maio de 2027', 'Envelope com reserva prudencial de 5%; 42% é equipamento (OS&E, sistemas) e o resto gasto operacional');
  const lab = ['OS&E e equipamento operacional', 'Pessoal (recrutamento, formação)', 'Operação, serviços e gerais', 'Marketing, marca e vendas', 'Sistemas e tecnologia', 'Reserva prudencial (5%)', 'Licenças, legal e seguros'];
  const val = [840742, 445290, 364000, 327411, 130093, 109127, 75000];
  s.addChart(pres.charts.BAR, [{ name: 'Pré-abertura', labels: lab.slice().reverse(), values: val.slice().reverse().map(v => v / 1000) }],
    Object.assign(chartBase('Pré-abertura por rubrica (milhares de €)'), { x: 0.6, y: 1.75, w: 8.2, h: 5.0, barDir: 'bar', chartColors: [H.olive], showValue: true, dataLabelPosition: 'outEnd', dataLabelFormatCode: '#,##0', valAxisHidden: true, valGridLine: { style: 'none' }, showLegend: false, catAxisLabelFontSize: 12 }));
  card(s, 9.2, 1.9, 3.5, 1.5, '957 k€', 'Equipamento (OS&E, IT, viaturas): ativo amortizado em 5 anos');
  card(s, 9.2, 3.6, 3.5, 1.5, '1 335 k€', 'Gasto operacional de 2027, antes da abertura (inclui reserva)');
  card(s, 9.2, 5.3, 3.5, 1.4, '8 k€', 'Margem até ao teto de 2,3 M€', { bigSize: 24 });
}
// ---------- 7 Fontes
{ const s = slide('Fontes de financiamento já asseguradas: 10,59 M€', 'Capitais próprios representam 76% das fontes já realizadas');
  const lab = ['Capitais próprios do acionista', 'Capitais próprios via financiamento CGD (Alísios)', 'Capitais próprios via Winds', 'Financiamento Novo Banco + TP', 'IVA já reembolsado pela AT'];
  const val = [2870000, 4500000, 683546.69, 2362573.5, 176586.94];
  s.addChart(pres.charts.DOUGHNUT, [{ name: 'Fontes', labels: lab, values: val }],
    Object.assign(chartBase(''), { x: 0.4, y: 1.7, w: 5.6, h: 5.1, holeSize: 58, chartColors: [H.dk, H.olive, H.stone, H.terra, H.grey], showLegend: false, showPercent: true, showValue: false, dataLabelColor: 'FFFFFF', dataLabelFontSize: 11 }));
  table(s, [['Fonte', 'Valor', 'Estado'], ...lab.map((l, i) => [l, eur(val[i]), i == 3 ? 'Contratado' : i == 4 ? 'Recebido' : 'Realizado']), R(['Total', eur(10592707), ''], 1)],
    { x: 6.3, y: 1.9, w: 6.4, colW: [3.7, 1.55, 1.15] });
  s.addText('Já pagos até hoje 9,67 M€ (c/IVA); saldo teórico disponível de 0,92 M€, a confirmar com o extrato bancário. O financiamento CGD de 4,5 M€ já foi realizado e entrou como capitais próprios; não está previsto outro financiamento além do pedido ao Novo Banco.', { x: 6.3, y: 4.6, w: 6.4, h: 1.2, fontSize: 12, color: C.accent4, isTextBox: true, margin: 0, valign: 'top' });
}
// ---------- 8 Pedido NB
{ const s = slide('Pedido ao Novo Banco: 8,6 M€ de novo financiamento', 'Fecha o custo total do projeto e o IVA da obra; a exposição total ao banco passa a 10,96 M€');
  const rows = [['CAPEX da obra (limite)', 16500000, ''], ['Pré-abertura', 2291662, ''], ['Financiamento do IVA', 400000, ''], ['Fontes já asseguradas', -10592707, ''], ['Novo financiamento', 8598955, 'b'], ['Novo Banco já contratado', 2362574, ''], ['Exposição total Novo Banco', 10961529, 'b']];
  let y = 1.85;
  rows.forEach(r => {
    const strong = r[2] == 'b';
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.6, y, w: 6.6, h: 0.55, rectRadius: 0.05, fill: { color: strong ? C.accent1 : C.background2 }, line: { color: strong ? C.accent1 : C.background2 }, objectName: 'linha' });
    s.addText(r[0], { x: 0.8, y, w: 4, h: 0.55, fontSize: 15, bold: strong, color: strong ? 'FFFFFF' : C.text1, valign: 'middle', margin: 0, isTextBox: true });
    s.addText((r[1] < 0 ? '– ' : r[0].startsWith('Novo f') || r[0].startsWith('Exp') ? '= ' : '+ ') + eur(Math.abs(r[1])), { x: 4.6, y, w: 2.4, h: 0.55, fontSize: 15, bold: strong, color: strong ? 'FFFFFF' : C.text1, align: 'right', valign: 'middle', margin: 0, isTextBox: true });
    y += 0.66;
  });
  s.addText([{ text: 'Condições assumidas no plano (a negociar)', options: { bold: true, color: C.accent1, fontSize: 16, breakLine: true } },
    { text: 'Tranche de investimento de 8,2 M€: taxa de 4,0%, carência de capital em 2027-2028 e 15 amortizações anuais constantes de 2029 a 2043.', options: { bullet: true, breakLine: true } },
    { text: 'Linha de IVA de 0,4 M€: utilizada em 2027 e reembolsada em 2028 com os reembolsos de IVA da AT.', options: { bullet: true, breakLine: true } },
    { text: 'Financiamento existente de 2,36 M€: 2,4%, reembolso de 2029 a 2040, como no plano de abril.', options: { bullet: true, breakLine: true } },
    { text: 'CAPEX previsto de 16,48 M€, abaixo do limite de 16,5 M€ usado no cálculo.', options: { bullet: true } } ],
    { x: 7.6, y: 1.85, w: 5.1, h: 4.9, fontSize: 14, color: C.text1, isTextBox: true, margin: 0, valign: 'top', paraSpaceAfter: 8 });
}
// ---------- 9 Pressupostos
pres.addSection({ title: 'Operação' }); sec = 'Operação';
{ const s = slide('Pressupostos operacionais', 'Face a abril: preços +18% com pequeno-almoço e jantar incluídos, pessoal até 33% das receitas e fees de 2% e 5,5%');
  s.addChart(pres.charts.BAR, [{ name: 'Ocupação', labels: ['Jan', 'Fev', 'Mar', 'Abr', 'Mai', 'Jun', 'Jul', 'Ago', 'Set', 'Out', 'Nov', 'Dez'], values: [30, 40, 50, 65, 70, 75, 85, 89, 82, 70, 40, 30] }],
    Object.assign(chartBase('Taxa de ocupação mensal a partir de 2028 (%)'), { x: 0.6, y: 1.75, w: 6.6, h: 4.9, barDir: 'col', chartColors: [H.olive], showValue: true, dataLabelPosition: 'outEnd', dataLabelFormatCode: '0', valAxisHidden: true, valGridLine: { style: 'none' }, showLegend: false }));
  table(s, [['Preço por noite (s/IVA)', 'Baixa', 'Média', 'Alta'], ['Duplo (39)', '266 €', '335 €', '484 €'], ['Suite (4)', '419 €', '588 €', '838 €']], { x: 7.6, y: 1.85, w: 5.1, colW: [2.1, 1.0, 1.0, 1.0] });
  s.addText([
    { text: 'Preço do quarto inclui pequeno-almoço (15 €) e jantar (35 €) por pessoa, com 2 pessoas por quarto: estes valores passam do alojamento para F&B, sem alterar a receita total.', options: { bullet: true, breakLine: true } },
    { text: 'Restaurante, bar e minibar, 75 casamentos e 100 reuniões por ano, como no plano de abril.', options: { bullet: true, breakLine: true } },
    { text: 'Preços: +3% em 2028 e +4% por ano até 2032 (alojamento); +3% nos complementares.', options: { bullet: true, breakLine: true } },
    { text: 'Custos: CMVMC 5% do VN + 40-45% do F&B + 40% dos jantares incluídos; FSE 18% do VN; pessoal de 2027 como no plano (+200 k€) e, a partir de 2028, até 33% das receitas; fees de gestão (Potência) de 2% das receitas até 2031 e 5,5% a partir de 2032.', options: { bullet: true, breakLine: true } },
    { text: '2027 tem 8 meses de operação (maio a dezembro).', options: { bullet: true } } ],
    { x: 7.6, y: 3.25, w: 5.1, h: 3.4, fontSize: 14, color: C.text1, isTextBox: true, margin: 0, valign: 'top', paraSpaceAfter: 8 });
}
// ---------- 10 Receitas e EBITDA
{ const s = slide('Receitas e EBITDA', 'Ano cruzeiro em 2032: ' + mE(B.rev[5]) + ' de vendas e ' + mE(B.ebitda[5]) + ' de EBITDA');
  const yrs = Y.slice(0, 6).map(String);
  const aloj = M.rev_aloj.slice(0, 6).map((v, i) => (v - M.vent_pa[i] - M.vent_j[i]) / 1e6); const pac = M.vent_pa.slice(0, 6).map((v, i) => (v + M.vent_j[i]) / 1e6); const comp = B.rev.slice(0, 6).map((v, i) => (v - M.rev_aloj[i]) / 1e6);
  s.addChart(pres.charts.BAR, [{ name: 'Alojamento (líquido)', labels: yrs, values: aloj }, { name: 'F&B: pequeno-almoço e jantar incluídos', labels: yrs, values: pac }, { name: 'Restaurante, bar e eventos', labels: yrs, values: comp }],
    Object.assign(chartBase('Volume de negócios (M€)'), { x: 0.6, y: 1.75, w: 6.3, h: 4.9, barDir: 'col', barGrouping: 'stacked', chartColors: [H.dk, H.olive, H.stone], showValue: true, dataLabelPosition: 'ctr', dataLabelFormatCode: '#,##0.0', dataLabelColor: 'FFFFFF', valAxisHidden: true, valGridLine: { style: 'none' }, showLegend: true, legendPos: 'b' }));
  table(s, [['milhares de €', ...yrs], ['Vendas', ...B.rev.slice(0, 6).map(kE)], ['CMVMC', ...M.cmv.slice(0, 6).map(v => kE(-v))], ['FSE', ...M.fse.slice(0, 6).map(v => kE(-v))], ['Pessoal', ...B.pes.slice(0, 6).map(v => kE(-v))], ['Fees de gestão', ...M.fee.slice(0, 6).map(v => kE(-v))], ['Pré-abertura', kE(-1334721), '0', '0', '0', '0', '0'],
    R(['EBITDA', ...B.ebitda.slice(0, 6).map(kE)], 1), ['Margem EBITDA', ...B.ebitda.slice(0, 6).map((v, i) => pct(v / B.rev[i], 0))]],
    { x: 7.2, y: 1.85, w: 5.5, colW: [1.6, 0.65, 0.65, 0.65, 0.65, 0.65, 0.65], fontSize: 11 });
  s.addText('2027 inclui 1,33 M€ de gastos de pré-abertura e só 8 meses de vendas. Pessoal limitado a 33% das receitas a partir de 2028. Fees de gestão da Potência: 2% das receitas até 2031 e 5,5% a partir de 2032.', { x: 7.2, y: 4.85, w: 5.5, h: 0.6, fontSize: 12, color: C.accent4, isTextBox: true, margin: 0 });
}
// ---------- 11 DR
pres.addSection({ title: 'Demonstrações financeiras' }); sec = 'Demonstrações financeiras';
{ const s = slide('Demonstração de resultados previsional', 'Resultado positivo a partir de 2028; as amortizações refletem o novo investimento');
  const idx = [0, 1, 2, 3, 4, 5, 8, 13]; const yrs = idx.map(i => String(Y[i]));
  const row = (n, a, b) => R([n, ...idx.map(i => kE(a[i]))], b);
  table(s, [['milhares de €', ...yrs], row('Vendas e serviços prestados', B.rev), row('EBITDA', B.ebitda, 1), row('Amortizações', B.dep.map(v => -v)), row('EBIT', B.ebit, 1), row('Juros', B.juros.map(v => -v)), row('Resultado antes de impostos', B.rev.map((v, i) => B.ebit[i] - B.juros[i])), row('IRC (20%)', B.imp.map(v => -v)), row('Resultado líquido', B.rl, 1)],
    { x: 0.6, y: 1.85, w: 12.1, colW: [3.3, 1.1, 1.1, 1.1, 1.1, 1.1, 1.1, 1.1, 1.1], fontSize: 13, rowH: 0.38 });
  s.addText('Amortizações: obra, projeto e licenças a 2% ao ano; FF&E a 12,5%; equipamento de pré-abertura a 20%. O prejuízo de 2027 é reportado para os anos seguintes. Taxa de IRC de 20%, como no plano de abril.', { x: 0.6, y: 5.6, w: 12.1, h: 0.8, fontSize: 12, color: C.accent4, isTextBox: true, margin: 0, valign: 'top' });
}
// ---------- 12 Serviço da dívida
{ const s = slide('Serviço da dívida e cobertura', 'DSCR entre ' + nf(Math.min(...B.dscr.slice(2)), 2) + 'x e ' + nf(Math.max(...B.dscr.slice(2, 13)), 2) + 'x a partir de 2029' + (Math.min(...B.dscr.slice(2)) < 1 ? '; em 2037 os meios gerados não cobrem o serviço da dívida' : ''));
  const yrs = Y.slice(1, 12).map(String);
  s.addChart(pres.charts.BAR, [{ name: 'EBITDA - IRC', labels: yrs, values: Y.slice(1, 12).map((y, i) => (B.ebitda[i + 1] - B.imp[i + 1]) / 1000) }, { name: 'Serviço da dívida (juros + capital)', labels: yrs, values: B.serv_div.slice(1, 12).map(v => v / 1000) }],
    Object.assign(chartBase('Meios gerados vs serviço da dívida (milhares de €)'), { x: 0.6, y: 1.75, w: 8.0, h: 4.3, barDir: 'col', chartColors: [H.olive, H.terra], showValue: false, valAxisLabelFormatCode: '#,##0', showLegend: true, legendPos: 'b' }));
  table(s, [['Ano', 'DSCR', 'Dívida (fim)'], ...Y.slice(1, 12).map((y, i) => [String(y), B.dscr[i + 1] ? nf(B.dscr[i + 1], 2) + 'x' : '–', kE(B.divida[i + 1]) + ' k€'])],
    { x: 9.0, y: 1.85, w: 3.7, colW: [0.9, 1.1, 1.7], fontSize: 11, rowH: 0.36 });
  s.addText('DSCR = (EBITDA – IRC – CAPEX de manutenção) / (juros + capital). 2028 só tem juros (carência). Em 2037 o CAPEX de manutenção de 330 k€ baixa o rácio para ' + nf(B.dscr[10], 2) + 'x.', { x: 0.6, y: 6.15, w: 8.0, h: 0.75, fontSize: 12, color: C.accent4, isTextBox: true, margin: 0, valign: 'top' });
}
// ---------- 13 Tesouraria
{ const s = slide('Tesouraria', 'A tesouraria mantém-se positiva em todos os anos, depois da pré-abertura e do serviço da dívida');
  s.addChart(pres.charts.LINE, [{ name: 'Caixa no fim do ano', labels: Y.map(String), values: B.caixa.map(v => v / 1000) }],
    Object.assign(chartBase('Saldo de tesouraria no fim do ano (milhares de €)'), { x: 0.6, y: 1.75, w: 8.0, h: 4.9, chartColors: [H.terra], lineSize: 3, lineDataSymbol: 'circle', lineDataSymbolSize: 7, showValue: true, dataLabelPosition: 't', dataLabelFormatCode: '#,##0', valAxisLabelFormatCode: '#,##0', showLegend: false }));
  card(s, 9.0, 1.9, 3.7, 1.5, kE(B.caixa[0]) + ' k€', 'Caixa no fim de 2027 (ponto mais baixo)');
  card(s, 9.0, 3.6, 3.7, 1.5, kE(B.caixa[13]) + ' k€', 'Caixa acumulada em 2040, sem distribuição de dividendos');
  s.addText('Ponto de partida: saldo teórico de 918 k€ (fontes menos pagamentos) em dezembro de 2026. O reembolso das prestações suplementares à Alísios II fica subordinado ao serviço da dívida.', { x: 9.0, y: 5.3, w: 3.7, h: 1.5, fontSize: 12, color: C.accent4, isTextBox: true, margin: 0, valign: 'top' });
}
// ---------- 14 Viabilidade
pres.addSection({ title: 'Viabilidade' }); sec = 'Viabilidade';
{ const s = slide('Viabilidade do projeto', 'VAL de ' + mE(B.val) + ' e TIR de ' + pct(B.tir, 1) + '; o VAL ' + BE_TXT);
  card(s, 0.6, 1.85, 2.9, 1.6, mE(B.val), 'VAL do projeto (abril: +1,16 M€)', { bigColor: C.accent1 });
  card(s, 3.75, 1.85, 2.9, 1.6, pct(B.tir, 1), 'TIR do projeto (abril: 8,96%)');
  card(s, 0.6, 3.65, 2.9, 1.6, mE(B.inv0 + 7215713 + 956942 + 1334721, 1), 'Investimento total considerado (com terreno)');
  card(s, 3.75, 3.65, 2.9, 1.6, (M.be < 1 ? '-' : '+') + pct(Math.abs(1 - M.be), BED), M.be < 1 ? 'Quebra de receitas que anula o VAL' : 'Aumento de receitas para VAL = 0');
  const S = M.sens;
  table(s, [['Cenário de receitas', 'VAL', 'TIR', 'DSCR mínimo', 'EBITDA 2032'], ...['0.9', '1', '1.1', '1.2'].map(k => { const o = S[k] || S[k + '.0']; return [k === '1' ? 'Base (preços +18%)' : ((+k > 1) ? '+' : '-') + Math.round(Math.abs(+k - 1) * 100) + '% receitas', mE(o.val), pct(o.tir), nf(o.dscr_min, 2) + 'x', mE(o.ebitda32)]; })],
    { x: 7.0, y: 1.85, w: 5.7, colW: [1.9, 1.0, 0.8, 1.0, 1.0], fontSize: 12 });
  s.addText('Metodologia do plano de abril (FCFF), com WACC de 7,5% em todos os anos (abril: 8,0% a 8,7%) e perpetuidade em 2040 com crescimento de 2,5%. A TIR inclui o valor residual, que depende do WACC. Caso base: preços por noite +18% com pequeno-almoço e jantar incluídos, pessoal até 33% das receitas a partir de 2028 e fees de gestão de 2% até 2031 e 5,5% a partir de 2032. Os cenários aplicam a variação a todas as receitas, com custos variáveis indexados e pessoal fixo até ao limite de 33%.', { x: 7.0, y: 3.85, w: 5.7, h: 1.4, fontSize: 12, color: C.accent4, isTextBox: true, margin: 0, valign: 'top' });
  s.addText((B.val > 0 ? 'Com preços 18% acima do plano de abril (pequeno-almoço e jantar incluídos), pessoal até 33% das receitas e fees de gestão de 2% até 2031 e 5,5% a partir de 2032, o projeto remunera o investimento de 20,3 M€ acima do custo do capital (TIR ' : 'Com fees de gestão de 2% até 2031 e 5,5% a partir de 2032, o projeto não remunera o investimento de 20,3 M€ ao custo do capital (TIR ') + pct(B.tir, 1) + ' vs WACC 7,5%).', { x: 0.6, y: 5.55, w: 12.1, h: 0.8, fontSize: 14, bold: true, color: C.text1, isTextBox: true, margin: 0, valign: 'top' });
}
// ---------- 15 Riscos e próximos passos
{ const s = slide('Pontos a confirmar e próximos passos', 'O que deve estar fechado antes de submeter o pedido ao banco');
  const blocks = [
    ['Receitas', 'Validar os novos preços (266 € a 484 € por noite num duplo, com pequeno-almoço e jantar) e o limite de 33% no pessoal com estudo de mercado e a gestão do hotel.'],
    ['Condições da dívida', 'Taxa, prazo e carência assumidos (4,0%, 15 anos + 2 de carência). Um prazo maior melhora o DSCR.'],
    ['Custo da obra', 'Adjudicar os 1,71 M€ em falta dentro das estimativas, para manter o CAPEX abaixo de 16,5 M€.'],
    ['Tesouraria e IVA', 'Confirmar o saldo bancário real e o calendário dos reembolsos de IVA (0,26 M€ pendentes).'],
    ['Estrutura de capital', 'Formalizar a subordinação do reembolso das prestações suplementares à Alísios II ao serviço da dívida.'],
    ['Pré-abertura', '70% do envelope ainda está por orçamentar; a margem até ao teto de 2,3 M€ é de 8 k€.'] ];
  blocks.forEach((b, i) => {
    const x = 0.6 + (i % 3) * 4.1, y = 1.85 + Math.floor(i / 3) * 2.45;
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w: 3.85, h: 2.2, rectRadius: 0.08, fill: { color: C.background2 }, line: { color: C.background2 }, objectName: 'bloco' });
    s.addShape(pres.shapes.OVAL, { x: x + 0.2, y: y + 0.2, w: 0.5, h: 0.5, fill: { color: C.accent1 }, line: { color: C.accent1 }, objectName: 'num' });
    s.addText(String(i + 1), { x: x + 0.2, y: y + 0.2, w: 0.5, h: 0.5, fontSize: 16, bold: true, color: 'FFFFFF', align: 'center', valign: 'middle', margin: 0, isTextBox: true });
    s.addText(b[0], { x: x + 0.85, y: y + 0.2, w: 2.8, h: 0.5, fontSize: 16, bold: true, color: C.text2, valign: 'middle', margin: 0, isTextBox: true });
    s.addText(b[1], { x: x + 0.2, y: y + 0.85, w: 3.45, h: 1.25, fontSize: 13, color: C.text1, valign: 'top', margin: 0, isTextBox: true });
  });
}
// ---------- 16 Fecho
{ const s = pres.addSlide({ masterName: 'CAPA', sectionTitle: sec });
  s.addText('Hotel Vale do Tempo', { x: 0.8, y: 2.3, w: 11, h: 1, fontSize: 44, bold: true, color: 'FFFFFF', fontFace: 'Cambria', isTextBox: true, margin: 0 });
  s.addText('Pedido de financiamento ao Novo Banco: 8,6 M€ para concluir a obra e abrir em maio de 2027', { x: 0.8, y: 3.4, w: 11, h: 0.6, fontSize: 18, color: C.accent3, isTextBox: true, margin: 0 });
  s.addText('Valeandro, Lda  ·  Avenida Infante D. Henrique, 83, 8200-261 Albufeira', { x: 0.8, y: 6.3, w: 11, h: 0.4, fontSize: 14, color: 'FFFFFF', isTextBox: true, margin: 0 });
}
(async () => { await pres.writeFile({ fileName: 'BP_Hotel_Vale_do_Tempo_2026-12.pptx' }); await applyTheme('BP_Hotel_Vale_do_Tempo_2026-12.pptx', THEME); console.log('ok'); })();
