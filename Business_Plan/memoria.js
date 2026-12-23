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

const children = [];
// ---------- CAPA
children.push(
  new Paragraph({ spacing: { before: 2600, after: 120 }, children: [run('MEMÓRIA DESCRITIVA E JUSTIFICATIVA', { size: 24, color: TERRA, bold: true, characterSpacing: 40 })] }),
  new Paragraph({ spacing: { after: 160 }, children: [new TextRun({ text: 'Hotel Vale do Tempo', font: HFONT, size: 64, bold: true, color: DK })] }),
  new Paragraph({ spacing: { after: 480 }, children: [run('Turismo em espaço rural de 5 estrelas · Vale de Pegas, Paderne, Albufeira', { size: 26, color: GREY })] }),
  new Paragraph({ border: { top: { style: BorderStyle.SINGLE, size: 12, color: TERRA, space: 12 } }, spacing: { after: 120 }, children: [run('Pedido de financiamento ao Novo Banco', { size: 28, bold: true })] }),
  new Paragraph({ spacing: { after: 80 }, children: [run('Novo financiamento: ' + mE(NEWF) + ' (tranche de investimento de ' + mE(NEWF - 400000) + ' e linha de IVA de 0,40 M€)', { size: 24 })] }),
  new Paragraph({ spacing: { after: 80 }, children: [run('Exposição total prevista ao banco: ' + mE(EXPO), { size: 24 })] }),
  new Paragraph({ spacing: { after: 1800 }, children: [run('Para apreciação do Comité de Investimento e do Comité de Risco', { size: 24, italics: true, color: GREY })] }),
  new Paragraph({ spacing: { after: 60 }, children: [run('Valeandro, Lda · NIF 509 939 180', { size: 22, bold: true })] }),
  new Paragraph({ spacing: { after: 60 }, children: [run('Avenida Infante D. Henrique, 83, 8200-261 Albufeira', { size: 22 })] }),
  new Paragraph({ spacing: { after: 60 }, children: [run(TODAY + ' · Documento confidencial', { size: 22, color: GREY })] }),
  BR());

// ---------- ÍNDICE
children.push(new Paragraph({ spacing: { after: 200 }, children: [new TextRun({ text: 'Índice', font: HFONT, size: 32, bold: true, color: DK })] }),
  ...["1. Sumário para decisão", "2. O pedido de financiamento", "3. O promotor e os acionistas", "4. A gestão: Potentia Group", "5. O projeto", "6. Ponto de situação da obra", "7. Investimento total", "8. Modelo operacional e pressupostos", "9. Projeções financeiras", "10. Capacidade de reembolso", "11. Testes de esforço", "12. Avaliação do projeto", "13. Matriz de riscos e mitigantes", "14. Conclusão", "Anexo A. Principais pressupostos", "Anexo B. Documentos de suporte"].map(t => new Paragraph({ spacing: { after: 100 }, border: { bottom: { style: BorderStyle.SINGLE, size: 2, color: GRID, space: 4 } }, children: [run(t, { size: 24 })] })), BR());

// ---------- 1 SUMÁRIO PARA DECISÃO
children.push(H1('1. Sumário para decisão'),
  P('A Valeandro, Lda solicita ao Novo Banco um novo financiamento de ' + mE(NEWF) + ' para concluir a construção e equipar o Hotel Vale do Tempo, um hotel rural de 5 estrelas com 43 quartos no Barrocal Algarvio, e para financiar a pré-abertura. A abertura está prevista para maio de 2027. O pedido fecha integralmente o plano de financiamento: não existe outra necessidade de fundos nem outro financiamento previsto.'),
  TBL([['Indicador', 'Valor'],
    ['Custo total do projeto (obra + pré-abertura, s/IVA)', mE(18771662)],
    ['Fontes já realizadas ou contratadas', mE(SRC) + ' (' + pct(SRC / TOTUSE, 0) + ' das aplicações)'],
    ['Investimento já pago (obra, s/IVA)', mE(9264287) + ' (' + pct(9264287 / 16480000, 0) + ' do CAPEX)'],
    ['Obra já adjudicada', mE(14766377) + ' (' + pct(14766377 / 16480000, 0) + ' do CAPEX)'],
    R(['Novo financiamento pedido', mE(NEWF)], 1),
    ['Exposição total prevista ao Novo Banco', mE(EXPO)],
    ['Capitais próprios e terreno no projeto', mE(EQ + LAND) + ' (' + pct((EQ + LAND) / (TOTUSE + LAND), 0) + ' do total)'],
    ['Volume de negócios no ano cruzeiro (2032)', mE(rev[5])],
    ['EBITDA no ano cruzeiro (2032)', mE(eb[5]) + ' (' + pct(eb[5] / rev[5], 0) + ' do VN)'],
    ['DSCR 2029–2036 (mínimo – máximo)', xx(dmin36) + ' – ' + xx(Math.max(...d0836))],
    ['Dívida líquida / EBITDA', xx(nd[1]) + ' em 2028; ' + xx(nd[4]) + ' em 2031; ' + xx(nd[7]) + ' em 2034'],
    ['VAL (WACC 7,5%) / TIR do projeto', mE(B.val) + ' / ' + pct(B.tir, 1)],
    ['Tesouraria mínima (fim de 2027) / em 2040', kE(B.caixa[0]) + ' k€ / ' + mE(B.caixa[13])]], [5600, 3426]),
  SP(),
  CALLOUT('Porque é um risco aceitável para o banco', [
    [['Risco de construção já largamente absorvido pelo promotor: ', { bold: true }], pct(14766377 / 16480000, 0) + ' da obra está adjudicada e ' + mE(9264287) + ' já foram pagos com capitais próprios e com o financiamento existente. O banco entra para concluir um ativo que já existe, não para o iniciar.'],
    [['Acionista com compromisso e experiência no setor: ', { bold: true }], 'o grupo explora o Hotel Alísios, em Albufeira, e já investiu ' + mE(EQ) + ' em capitais próprios, a que se soma o terreno (' + mE(LAND) + '). A exposição do banco fica em ' + pct(EXPO / (TOTUSE + LAND), 0) + ' do investimento total.'],
    [['Capacidade de reembolso demonstrada no caso base: ', { bold: true }], 'o DSCR médio de 2029 a 2040 é de ' + xx(davg) + ', com tesouraria positiva em todos os anos e dívida líquida/EBITDA abaixo de 3,5x a partir de 2031.'],
    [['Operador com histórico comprovado: ', { bold: true }], 'o hotel será gerido pela Potentia Group, que opera o Hotel Alísios há 36 anos com uma margem EBITDA na ordem dos 40%, acima dos ' + pct(eb[5] / rev[5], 0) + ' assumidos neste plano, e com uma equipa de gestão formada em operadores internacionais.'],
    [['Ativo real e de longa duração: ', { bold: true }], 'propriedade de 61 520 m² com 3 998 m² de construção nova, num segmento (turismo rural de luxo no Algarve) com oferta escassa e barreiras de licenciamento elevadas.'],
    [['Transparência sobre os riscos: ', { bold: true }], 'o documento apresenta os pontos fracos do plano (ano de 2037, sensibilidade às receitas, preços acima do plano de abril) e as medidas de mitigação propostas, incluindo uma conta de reserva do serviço da dívida.']]),
  BR());

// ---------- 2 PEDIDO
children.push(H1('2. O pedido de financiamento'),
  H2('2.1 Montante e finalidade'),
  P('O novo financiamento destina-se exclusivamente a cobrir a diferença entre as aplicações do projeto e as fontes já asseguradas. As aplicações consideram o CAPEX da obra pelo teto de 16,5 M€ (o orçamento atual é de 16,48 M€), o envelope de pré-abertura e o financiamento temporário do IVA da obra.'),
  TBL([['Aplicações', 'Valor', 'Fontes', 'Valor'],
    ['CAPEX da obra (teto)', eur(16500000), 'Capitais próprios do acionista', eur(2870000)],
    ['Pré-abertura', eur(2291662), 'Capitais próprios via financiamento CGD (Alísios)', eur(4500000)],
    ['Financiamento do IVA', eur(400000), 'Capitais próprios via Winds', eur(683547)],
    ['', '', 'Financiamento Novo Banco existente + TP', eur(NB_OLD)],
    ['', '', 'IVA já reembolsado pela AT', eur(176587)],
    HI(['', '', 'Novo financiamento Novo Banco', eur(NEWF)]),
    R(['Total', eur(16500000 + 2291662 + 400000), 'Total', eur(TOTUSE)], 1)], [2700, 1500, 3326, 1500], { leftCols: [2] }),
  NOTE('Valores s/IVA. O financiamento de 4,5 M€ da CGD foi contraído pela acionista Alísios II e entrou no projeto como capitais próprios; não está previsto qualquer outro financiamento além do agora pedido. O terreno e os prédios (1,56 M€) foram entregues em espécie e não constam do quadro.'),
  H2('2.2 Condições propostas'),
  P('As condições abaixo são as assumidas no plano de negócio e servem de base à negociação. O plano demonstra capacidade de reembolso com estas condições e indica, no capítulo 11, o efeito de condições menos favoráveis.'),
  TBL([['Facilidade', 'Montante', 'Condições assumidas'],
    ['Tranche de investimento', eur(NEWF - 400000), 'Taxa de 4,0%; utilização em 2027; carência de capital em 2027 e 2028; 15 amortizações anuais constantes de 2029 a 2043'],
    ['Linha de IVA', eur(400000), 'Utilizada em 2027 e reembolsada em 2028 com os reembolsos de IVA da AT'],
    ['Financiamento existente', eur(NB_OLD), 'Taxa de 2,4%; reembolso de 2029 a 2040, sem alteração'],
    R(['Exposição total', eur(EXPO), ''], 1)], [2300, 1500, 5226], { leftCols: [2] }),
  H2('2.3 Garantias e compromissos que o promotor está disponível para discutir'),
  P('Para alinhar os interesses do acionista com os do banco, propõe-se que o pacote de garantias e obrigações inclua, entre outros a acordar:'),
  BUL([['Hipoteca sobre o imóvel ', { bold: true }], '(terreno, edifícios e benfeitorias) em primeiro grau, ou em grau que o banco considere adequado face ao financiamento existente.']),
  BUL([['Subordinação ', { bold: true }], 'do reembolso das prestações suplementares e de quaisquer créditos dos sócios ao serviço da dívida bancária; sem distribuição de dividendos enquanto o DSCR do ano anterior for inferior ao limite acordado.']),
  BUL([['Conta de reserva do serviço da dívida ', { bold: true }], '(DSRA) equivalente a 6 meses de serviço da dívida (cerca de 0,55 M€), constituída com a tesouraria gerada até ao fim de 2029.']),
  BUL([['Domiciliação das receitas ', { bold: true }], 'do hotel no Novo Banco e reporte financeiro trimestral (ocupação, preço médio, EBITDA e tesouraria).']),
  BUL([['Seguros de construção e de exploração ', { bold: true }], 'com o banco como beneficiário.']),
  NOTE('A estrutura final de garantias e rácios (covenants) depende da negociação com o banco e da aprovação dos sócios.'),
  SP());

// ---------- 3 PROMOTOR
children.push(H1('3. O promotor e os acionistas'),
  P('A Valeandro, Lda (NIF 509 939 180) é uma sociedade por quotas com capital social de 50 000 €, com sede em Albufeira e CAE 55106 (hotelaria em espaço rural). Foi constituída em 2011 com o objetivo de desenvolver e explorar o Hotel Vale do Tempo.'),
  TBL([['Sócio', 'Participação', 'Papel no projeto'],
    ['Alísios II – Imobiliária e Turismo, S.A.', '52%', 'Acionista de referência; principal financiador do projeto através de capitais próprios'],
    ['José Carlos Gomes Leandro', '48%', 'Sócio-gerente; promotor do projeto desde a origem']], [3300, 1300, 4426], { leftCols: [2] }),
  SP(),
  P('O grupo explora o Hotel Alísios, em Albufeira, e conhece o mercado hoteleiro do Algarve, a sazonalidade da região e as exigências operacionais de uma unidade em funcionamento. A gestão da operação do Hotel Vale do Tempo fica a cargo da Potentia Group, a plataforma de investimento e gestão hoteleira do grupo (capítulo 4), com fees de gestão de 2% das receitas nos primeiros cinco anos (2027 a 2031) e de 5,5% a partir de 2032. Este escalonamento alivia a operação nos anos de arranque, precisamente quando o serviço da dívida começa.'),
  P(['O compromisso financeiro do acionista é o principal indicador de alinhamento: até à data, entraram no projeto ', ['' + mE(EQ), { bold: true }], ' de capitais próprios, a que se soma o terreno entregue em espécie (' + mE(LAND) + '). No total, ', [mE(EQ + LAND), { bold: true }], ' de capital do acionista em risco, mais do que o novo financiamento agora pedido.']),
);

// ---------- 4 POTENTIA
children.push(H1('4. A gestão: Potentia Group'),
  P('A operação do Hotel Vale do Tempo será assegurada pela Potentia Group, a plataforma de investimento e gestão hoteleira do grupo dos acionistas. A Potentia reúne numa só estrutura o investimento, o reposicionamento, a gestão e a operação de hotéis, a par do imobiliário e da gestão de compras. O Vale do Tempo não é gerido por um operador externo sem ligação ao ativo: é gerido por quem o promoveu, o financiou e o vai explorar durante a vida do empréstimo.'),
  P('A Potentia está em crescimento ativo, com o objetivo de integrar 1 a 2 novos ativos em cada ciclo de 24 meses, seja por aquisição, seja por contratos de gestão e exploração para terceiros. O Vale do Tempo é o projeto de referência dessa estratégia: o primeiro resort de luxo de nova geração da plataforma e a prova de que o modelo testado no Hotel Alísios se aplica a novos ativos.'),
  H2('4.1 A plataforma em números'),
  TBL([['Indicador', 'Valor'],
    ['Chaves no portefólio hoteleiro', '160 (117 em operação no Hotel Alísios e 43 em desenvolvimento no Vale do Tempo)'],
    ['Valor indicativo do portefólio', 'Cerca de 85 M€ (estimativa interna agregada, julho de 2026)'],
    ['Áreas de atividade', 'Hotelaria, imobiliário e gestão de compras (Winds)'],
    ['Ritmo de crescimento ambicionado', '1 a 2 novos ativos por ciclo de 24 meses, para aquisição e/ou exploração'],
    ['Winds – gestão de compras', 'Volume de negócios ambicionado de 100 M€ em cinco anos, com parceiros nacionais e internacionais']], [3200, 5826], { leftCols: [1] }),
  NOTE('Fonte: apresentação institucional da Potentia Group (2026). Valores do portefólio e margens são dados internos da Potentia.'),
  H2('4.2 O histórico: Hotel Alísios'),
  P('O Hotel Alísios, em Albufeira, é a demonstração prática da capacidade operacional do grupo no mesmo mercado onde o Vale do Tempo vai operar: a mesma região, a mesma sazonalidade, os mesmos canais de venda e a mesma base de fornecedores.'),
  TBL([['Indicador', 'Hotel Alísios'],
    ['Operação', '117 chaves, em operação contínua desde 1990 (36 anos)'],
    ['Margem EBITDA recorrente', 'Na ordem dos 40% (dados internos Potentia)'],
    ['Satisfação dos hóspedes', 'Booking.com 9,0/10 com 724 avaliações (localização 9,6/10)'],
    ['Reconhecimentos', 'TUI Global (2022 a 2026), Travelife Gold (2015 a 2025), PME Excelência em várias edições'],
    ['Certificações', 'ISO 9001 (qualidade) e ISO 14001 (ambiente)'],
    ['Reinvestimento', 'Intervenções quase bienais no ativo; última renovação em 2024']], [3200, 5826], { leftCols: [1] }),
  NOTE('Fontes indicadas pela Potentia: hotelalisios.com, Booking.com, IAPMEI e Município de Albufeira (consulta em julho de 2026); dados financeiros da Potentia.'),
  H2('4.3 A equipa de gestão'),
  P('A equipa de direção da Potentia vem de grandes plataformas hoteleiras e de investimento, com experiência em aquisições de escala, financiamento, CAPEX e gestão de receita:'),
  TBL([['Nome e função', 'Percurso', 'Contributo para o Vale do Tempo'],
    ['Sérgio Leandro – Fundador e CEO', 'Highgate Portugal (SVP Operations); COO com liderança integral do grupo; Project Crow (850 M€, 18 hotéis, à data a maior aquisição de um portefólio imobiliário em Portugal)', 'Estratégia do ativo, liderança da operação e relação com investidores e financiadores'],
    ['José Silva Pais – CFO', 'Mais de 30 anos em finanças e administração; Highgate Portugal, NAU e Cabelte', 'Orçamento, tesouraria, reporte ao banco e cumprimento dos rácios'],
    ['Pedro Delgado – Chief Technical Operations Officer', 'Highgate Portugal e Cascade; liderou mais de 100 M€ de CAPEX em vários ativos', 'Conclusão da obra, controlo do investimento, entrada em operação e novos negócios'],
    ['Mafalda Leandro – Chief Revenue Officer', '10 anos em gestão de receita em Londres; venda direta em hotéis independentes', 'Preço, canais de distribuição, venda direta e proteção da margem']], [2600, 3426, 3000], { leftCols: [1, 2], size: 18 }),
  H2('4.4 O modelo de gestão'),
  P('A Potentia aplica um modelo completo de contrato de gestão hoteleira (HMA), com reporting, standards e controlo ao nível dos grandes operadores internacionais:'),
  BUL([['Estratégia do ativo: ', { bold: true }], 'posicionamento, plano a 5 anos e roteiro de valorização.']),
  BUL([['Receita, distribuição e dados: ', { bold: true }], 'sistemas de gestão de receita, de propriedade e de business intelligence (RMS, PMS e BI), previsão, gestão de canais, venda direta e ritmo de reservas.']),
  BUL([['Operação e margem: ', { bold: true }], 'serviço, dimensionamento de equipas, produtividade, compras e custos.']),
  BUL([['Finanças e governação: ', { bold: true }], 'contabilidade segundo o USALI (o padrão contabilístico da hotelaria internacional), orçamento, previsões, tesouraria e reporte ao proprietário.']),
  BUL([['CAPEX, FF&E e projetos: ', { bold: true }], 'reserva de FF&E, concursos, prazos, custos e entrada em operação.']),
  BUL([['Liderança e pré-abertura: ', { bold: true }], 'mobilização e formação das equipas, standards de serviço e abertura.']),
  H2('4.5 O impacto no projeto'),
  P('O conhecimento da Potentia atua diretamente sobre os pressupostos e os riscos que mais pesam neste plano:'),
  TBL([['Risco ou pressuposto do plano', 'O que a Potentia aporta'],
    ['Conclusão da obra e pré-abertura (2,29 M€)', 'A equipa técnica que já controla a obra (adjudicações, autos, trabalhos a mais e a menos) conduz a entrada em operação, com experiência de mais de 100 M€ de CAPEX e de aberturas de hotéis.'],
    ['Preço médio e ocupação', 'Gestão de receita profissional, sistemas RMS e conhecimento do mercado do Algarve; carteira de operadores e agências já trabalhada no Hotel Alísios (incluindo a TUI).'],
    ['Comissões e canais', 'Estratégia de venda direta, que reduz a dependência das agências online e protege a margem.'],
    ['Pessoal até 33% das receitas', 'Dimensionamento de equipas por época, polivalência e partilha de serviços com o Hotel Alísios (formação, manutenção especializada, back-office).'],
    ['Custos de compras (CMVMC e FSE)', 'Gestão de compras centralizada através da Winds, com escala do grupo na negociação com fornecedores.'],
    ['Margem EBITDA', 'O plano assume ' + pct(eb[5] / rev[5], 0) + ' em 2032, bem abaixo da margem de cerca de 40% que o grupo obtém no Hotel Alísios.'],
    ['Reporte e controlo pelo banco', 'Reporte financeiro segundo o USALI, orçamento e previsões de tesouraria; o CFO responde diretamente pelo cumprimento dos rácios.']], [3000, 6026], { leftCols: [1], size: 18 }),
  SP(),
  CALLOUT('A segurança que dá ao banco', [
    [['Operador comprovado no mesmo mercado: ', { bold: true }], '36 anos de operação contínua no Algarve, sem curva de aprendizagem sobre a região, a sazonalidade ou os canais.'],
    [['Margem de segurança nos custos: ', { bold: true }], 'a margem EBITDA do plano (' + pct(eb[5] / rev[5], 0) + ') fica cerca de 10 pontos abaixo do que o grupo já obtém. Cada ponto adicional de margem em 2032 representa cerca de ' + kE(rev[5] * 0.01) + ' k€ de meios libertos por ano para o serviço da dívida.'],
    [['Alinhamento total de interesses: ', { bold: true }], 'o gestor é o próprio grupo acionista. A Potentia investe para operar e opera para valorizar: não tem incentivo a maximizar fees à custa do ativo, e os fees de gestão estão reduzidos a 2% nos primeiros cinco anos.'],
    [['Continuidade e escala: ', { bold: true }], 'uma plataforma em crescimento, com relações preferenciais com financiadores e parceiros de capital, dá ao Vale do Tempo acesso a compras, sistemas e equipas que um hotel independente de 43 quartos não teria sozinho.'],
    [['Governação e informação: ', { bold: true }], 'standards de reporte de operador internacional, com a informação de que o banco precisa para acompanhar o crédito.']]),
);

// ---------- 4 PROJETO
children.push(H1('5. O projeto'),
  H2('5.1 Conceito e produto'),
  P('O Hotel Vale do Tempo é um empreendimento turístico em espaço rural de categoria 5 estrelas, implantado numa propriedade de cerca de 61 520 m² em Vale de Pegas, freguesia de Paderne, concelho de Albufeira. O projeto recupera e integra ruínas existentes, com um edifício principal de áreas comuns e parte do alojamento e várias unidades independentes, num total de cerca de 3 998 m² de construção.'),
  TBL([['Característica', 'Descrição'],
    ['Categoria', 'Turismo em espaço rural – hotel rural, 5 estrelas'],
    ['Alojamento', '43 quartos: 39 duplos e 4 suites'],
    ['Oferta complementar', 'Restaurante, bar, sala de pequenos-almoços, eventos (casamentos e reuniões), SPA e wellness, piscina'],
    ['Propriedade / construção', '61 520 m² / 3 998 m²'],
    ['Localização', 'Barrocal Algarvio, junto a Paderne, a minutos da A2 e com acesso rápido às praias de Albufeira e ao aeroporto de Faro'],
    ['Abertura prevista', 'Maio de 2027']], [2600, 6426], { leftCols: [1] }),
  H2('5.2 Posicionamento'),
  P('O hotel posiciona-se no segmento de turismo rural de luxo, um nicho com oferta reduzida no Algarve, onde a maior parte da capacidade hoteleira de 5 estrelas está concentrada no litoral e em grandes unidades. A proposta de valor assenta em quatro elementos que dificilmente se replicam:'),
  BUL([['Escala e privacidade: ', { bold: true }], '43 quartos numa propriedade de mais de 6 hectares, o que corresponde a uma densidade muito baixa e a uma experiência difícil de oferecer no litoral.']),
  BUL([['Localização com dupla atratividade: ', { bold: true }], 'o sossego do Barrocal a poucos minutos da costa, das praias e dos campos de golfe da região de Albufeira e Vilamoura.']),
  BUL([['Barreiras à entrada: ', { bold: true }], 'o licenciamento de nova oferta hoteleira em solo rural é longo e restritivo; um projeto licenciado, com a obra em fase avançada, tem valor de escassez.']),
  BUL([['Produto completo: ', { bold: true }], 'pacote com pequeno-almoço e jantar incluídos, SPA e eventos, que aumenta a receita por hóspede e a estadia média e reduz a dependência do preço do quarto isolado.']),
  P('A oferta complementar de eventos (75 casamentos e 100 reuniões por ano no plano) e de restauração permite atenuar a sazonalidade do Algarve, porque grande parte destes eventos se realiza na primavera e no outono.'),
  SP());

// ---------- 5 OBRA
children.push(H1('6. Ponto de situação da obra'),
  P('A obra está em fase avançada, com o empreiteiro geral (Oreco) em obra e o controlo de custos feito em mapa próprio, conciliado com os autos, as faturas e o mapa de pagamentos da responsável financeira. Os trabalhos a mais e a menos (TEC) são aprovados um a um pelo dono de obra.'),
  TBL([['Indicador (22/12/2026, s/IVA)', 'Valor', '% do CAPEX'],
    ['Investimento adjudicado', eur(14766377), pct(14766377 / 16480000, 0)],
    ['Do qual já pago', eur(9264287), pct(9264287 / 16480000, 0)],
    ['Adjudicado por pagar', eur(5502090), pct(5502090 / 16480000, 0)],
    ['Ainda por adjudicar (estimativa)', eur(1713622), pct(1713622 / 16480000, 0)],
    R(['CAPEX previsto', eur(16480000), '100%'], 1),
    ['Retenções de garantia em poder do dono de obra', eur(416121), '']], [5000, 2200, 1826]),
  SP(),
  P('Três factos reduzem o risco de conclusão:'),
  BUL([['A maior parte do custo está fixada: ', { bold: true }], 'apenas ' + pct(1713622 / 16480000, 0) + ' do CAPEX está por adjudicar, e as rubricas em falta (acabamentos, equipamento e arranjos) são de menor complexidade técnica.']),
  BUL([['O orçamento tem um teto: ', { bold: true }], 'o pedido ao banco foi calculado com o teto de 16,5 M€, acima do orçamento atual.']),
  BUL([['Calendário controlado: ', { bold: true }], 'a conclusão da obra foi comunicada às entidades para a última semana de abril de 2027, e o alvará de construção foi prorrogado até 14/01/2028, o que dá margem para eventuais atrasos sem risco de licenciamento.']),
  H1('7. Investimento total'),
  TBL([['Rubrica (s/IVA)', 'Valor', '%'],
    ['Construção – obra civil', eur(14768419), pct(14768419 / 18771662)], ['FF&E – mobiliário e equipamento', eur(1184732), pct(1184732 / 18771662)],
    ['Projeto, arquitetura e especialidades', eur(316052), pct(316052 / 18771662)], ['Taxas e licenças', eur(67042), pct(67042 / 18771662)],
    ['Outros por adjudicar', eur(143755), pct(143755 / 18771662)], R(['Subtotal obra (CAPEX)', eur(16480000), pct(16480000 / 18771662)], 1),
    ['Pré-abertura', eur(2291662), pct(2291662 / 18771662)],
    R(['Custo total do projeto', eur(18771662), '100%'], 1), ['Terreno e prédios (entrada em espécie)', eur(LAND), '–'],
    R(['Investimento total com terreno', eur(18771662 + LAND), ''], 1)], [5400, 2100, 1526]),
  SP(),
  P('O orçamento de pré-abertura (2,29 M€) foi preparado rubrica a rubrica e inclui uma reserva prudencial de 5%. Cerca de 957 k€ correspondem a equipamento operacional (OS&E, sistemas e viaturas), que é ativo amortizável, e 1 335 k€ a gastos de 2027 antes da abertura (recrutamento e formação de pessoal, marketing, serviços e seguros).'),
  P('Face ao plano de abril de 2026 (11,2 M€ de obra e mobiliário, sem terreno), o investimento sobe para 16,48 M€ e a pré-abertura passa a estar orçamentada. Este plano incorpora o custo real da obra, já adjudicada em 90%, e não uma estimativa de projeto.'),
  SP());

// ---------- 7 PRESSUPOSTOS
children.push(H1('8. Modelo operacional e pressupostos'),
  P('O plano parte do estudo de viabilidade de abril de 2026 (Luck Consultores) e mantém a sua ocupação, estrutura de custos e calendário. As alterações face a esse estudo estão identificadas uma a uma e todos os cálculos estão num livro Excel com fórmulas, que acompanha este documento.'),
  H2('8.1 Alojamento'),
  TBL([['Preço por noite (s/IVA)', 'Baixa', 'Média', 'Alta'],
    ['Duplo (39) – plano de abril', '225 €', '284 €', '410 €'], R(['Duplo (39) – este plano (+18%)', '266 €', '335 €', '484 €'], 1),
    ['Suite (4) – plano de abril', '355 €', '498 €', '710 €'], R(['Suite (4) – este plano (+18%)', '419 €', '588 €', '838 €'], 1)], [4226, 1600, 1600, 1600]),
  SP(),
  BUL([['Preço do quarto com pacote: ', { bold: true }], 'o preço inclui pequeno-almoço e jantar para duas pessoas. Por isso, o preço foi ajustado em +18% face ao plano de abril, em que estas refeições eram pagas à parte ou não estavam incluídas.']),
  BUL([['Ventilação: ', { bold: true }], '15 € de pequeno-almoço e 35 € de jantar por pessoa e por noite (2 pessoas por quarto) saem da receita de alojamento e são registados em F&B. A ventilação não altera a receita total; serve para que cada departamento tenha a sua receita e o seu custo.']),
  BUL([['Ocupação: ', { bold: true }], 'média anual de ' + pct(rn[1] / (43 * 365), 0) + ' a partir de 2028, com perfil mensal de 30% (janeiro e dezembro) a 89% (agosto), como no plano de abril. 2027 tem 8 meses de operação (maio a dezembro).']),
  BUL([['Evolução dos preços: ', { bold: true }], '+3% em 2028 e +4% por ano até 2032 no alojamento; +3% por ano nos serviços complementares; valores constantes a partir de 2032 (prudente: sem inflação nos anos seguintes).']),
  TBL([['Indicador', '2028', '2030', '2032'],
    ['Quartos-noite vendidos', nf(rn[1]), nf(rn[3]), nf(rn[5])],
    ['Preço médio por quarto ocupado (com pacote)', eur(adr[1]), eur(adr[3]), eur(adr[5])],
    ['Preço médio líquido de pequeno-almoço e jantar', eur(adrl[1]), eur(adrl[3]), eur(adrl[5])],
    ['RevPAR (receita de alojamento por quarto disponível)', eur(M.rev_aloj[1] / (43 * 365)), eur(M.rev_aloj[3] / (43 * 365)), eur(M.rev_aloj[5] / (43 * 365))]], [5126, 1300, 1300, 1300]),
  H2('8.2 Serviços complementares'),
  P('Mantêm-se as receitas do plano de abril: restaurante (40% de captação a 50 € por pessoa), bar e minibar, 75 casamentos e 100 reuniões por ano. Em 2032 representam ' + mE(co[5]) + ' (' + pct(co[5] / rev[5], 0) + ' do volume de negócios).'),
  H2('8.3 Custos operacionais'),
  BUL([['CMVMC: ', { bold: true }], '5% do volume de negócios em consumíveis, mais o custo direto de F&B do plano de abril (40% a 45%) e 40% do valor dos jantares incluídos para os hóspedes que o plano de abril não previa no restaurante.']),
  BUL([['FSE: ', { bold: true }], '18% do volume de negócios (energia, manutenção, lavandaria, comissões de vendas, seguros e serviços).']),
  BUL([['Pessoal: ', { bold: true }], 'em 2027 o valor do plano de abril (73 colaboradores) com um reforço de 200 k€ por ano. A partir de 2028, os gastos com pessoal ficam limitados a 33% das receitas, um objetivo de gestão definido pelo promotor, a contratualizar com a gestora, que obriga a dimensionar as equipas à ocupação de cada época.']),
  BUL([['Fees de gestão: ', { bold: true }], '2% das receitas de 2027 a 2031 e 5,5% a partir de 2032.']),
  BUL([['Manutenção: ', { bold: true }], 'CAPEX de renovação de 330 k€ em 2037, além da manutenção corrente incluída nos FSE.']),
  SP());

// ---------- 8 PROJEÇÕES
const y6 = [0, 1, 2, 3, 4, 5];
children.push(H1('9. Projeções financeiras'),
  IMG('md/receitas.png', 600, 272), NOTE('Volume de negócios por departamento e EBITDA, em M€.'),
  TBL([['milhares de €', ...y6.map(i => String(Y[i]))],
    ['Alojamento (líquido)', ...y6.map(i => kE(al[i]))], ['F&B: pequeno-almoço e jantar', ...y6.map(i => kE(pac[i]))], ['Restaurante, bar e eventos', ...y6.map(i => kE(co[i]))],
    R(['Volume de negócios', ...y6.map(i => kE(rev[i]))], 1),
    ['CMVMC', ...y6.map(i => kE(-M.cmv[i] * 0 - (rev[i] - eb[i] - B.pes[i] - M.fee[i] - 0.18 * rev[i] - (i == 0 ? 1334720.82 : 0))))],
    ['FSE', ...y6.map(i => kE(-0.18 * rev[i]))], ['Pessoal', ...y6.map(i => kE(-B.pes[i]))], ['Fees de gestão', ...y6.map(i => kE(-M.fee[i]))],
    ['Pré-abertura', kE(-1334720.82), '0', '0', '0', '0', '0'],
    R(['EBITDA', ...y6.map(i => kE(eb[i]))], 1), ['Margem EBITDA', ...y6.map(i => pct(eb[i] / rev[i], 0))],
    ['Resultado líquido', ...y6.map(i => kE(B.rl[i]))]], [2726, 1050, 1050, 1050, 1050, 1050, 1050], { size: 18 }),
  SP(),
  P('A partir de 2028, primeiro ano completo, o hotel gera um EBITDA de ' + mE(eb[1]) + ' (' + pct(eb[1] / rev[1], 0) + ' do volume de negócios) e um resultado líquido positivo. O ano de 2027 é negativo por incluir 1,33 M€ de gastos de pré-abertura e apenas 8 meses de vendas; este efeito está totalmente financiado no plano. Em 2032, com o aumento dos fees de gestão para 5,5%, a margem estabiliza em ' + pct(eb[5] / rev[5], 0) + ' (EBITDA de ' + nf(eb[5] / 43 / 1000, 1) + ' k€ por quarto).'),
  SP());

// ---------- 9 REEMBOLSO
const yr = [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13];
children.push(H1('10. Capacidade de reembolso'),
  P('A análise de crédito deve assentar nos fluxos de caixa que o hotel gera para pagar a dívida. O quadro seguinte mostra, ano a ano, os meios libertos (EBITDA depois de impostos e do CAPEX de manutenção), o serviço total da dívida e o rácio de cobertura (DSCR).'),
  TBL([['Ano', 'EBITDA', 'IRC', 'Manut.', 'Serviço da dívida', 'DSCR', 'Dívida (fim)', 'Tesouraria (fim)', 'DL / EBITDA'],
    ...yr.map(i => { const r = [String(Y[i]), kE(eb[i]), kE(-B.imp[i]), kE(Y[i] == 2037 ? -330000 : 0), kE(B.serv_div[i]), ds[i] ? xx(ds[i]) : '–', kE(B.divida[i]), kE(B.caixa[i]), nd[i] > 0 ? xx(nd[i]) : 'caixa líquida']; return Y[i] == 2037 ? HI(r) : r; })],
    [700, 950, 800, 800, 1150, 850, 1200, 1250, 1326], { size: 17 }),
  NOTE('Milhares de €. DSCR = (EBITDA − IRC − CAPEX de manutenção) / (juros + capital). 2028 só tem juros (carência). DL = dívida bancária − tesouraria.'),
  IMG('md/dscr.png', 600, 240),
  CALLOUT('Leitura para o comité de risco', [
    ['O DSCR situa-se entre ' + xx(dmin36) + ' e ' + xx(Math.max(...d0836)) + ' de 2029 a 2036 e sobe para ' + xx(ds[11]) + '–' + xx(ds[13]) + ' a partir de 2038. A média de 2029 a 2040 é de ' + xx(davg) + '.'],
    [['2037 é o único ano mais apertado (' + xx(ds[10]) + ') ', { bold: true }], 'e por uma razão conhecida e planeada: a renovação de 330 k€. Sem esse investimento, a cobertura nesse ano seria de ' + xx(dscr37x) + '. No fim de 2036 o hotel terá ' + mE(B.caixa[9]) + ' de tesouraria acumulada, mais de 11 vezes o valor da renovação, que pode ser paga com essa reserva sem afetar o serviço da dívida.'],
    ['A dívida líquida/EBITDA desce de ' + xx(nd[1]) + ' em 2028 para ' + xx(nd[4]) + ' em 2031 e ' + xx(nd[7]) + ' em 2034; o hotel passa a ter caixa líquida em 2037.'],
    ['A tesouraria é positiva em todos os anos, mesmo no ponto mais baixo (fim de 2027: ' + kE(B.caixa[0]) + ' k€), e acumula ' + mE(B.caixa[13]) + ' em 2040 sem distribuição de dividendos.']]),
  SP(),
  IMG('md/divida.png', 600, 240), NOTE('Evolução da dívida bancária e da tesouraria no fim de cada ano, em M€.'),
  SP());

// ---------- 10 STRESS
const st = (lab, o, hi) => { const r = [lab, mE(o.val), pct(o.tir, 1), xx(o.dmin), xx(o.davg), kE(o.cmin) + ' k€']; return hi ? R(r, 1) : r; };
children.push(H1('11. Testes de esforço'),
  P('Um plano de negócio só é útil para o banco se mostrar o que acontece quando os pressupostos falham. Testámos a quebra de receitas, a subida da taxa de juro e uma combinação das duas. Para não sobrestimar a resiliência, apresentamos dois casos: (A) o limite de 33% ajusta o pessoal à receita, como faria a gestão; (B) o pessoal mantém-se ao nível do caso base, mesmo com menos receitas (caso mais severo).'),
  TBL([['Cenário', 'VAL', 'TIR', 'DSCR mínimo', 'DSCR médio', 'Caixa mínima'],
    st('Caso base', SC.base, 1),
    st('Receitas −5% (A)', SC['rev0.95']), st('Receitas −10% (A)', SC['rev0.9']), st('Receitas −15% (A)', SC['rev0.85']),
    st('Receitas −5% (B, pessoal fixo)', SF['rev0.95']), st('Receitas −10% (B, pessoal fixo)', SF['rev0.9']), st('Receitas −15% (B, pessoal fixo)', SF['rev0.85']),
    st('Taxa de juro de 5,0% (+1 p.p.)', SC['rate0.05']), st('Taxa de juro de 6,0% (+2 p.p.)', SC['rate0.06']),
    st('Receitas −10% e taxa de 5,0% (B)', SF.comb),
    st('Amortização em 20 anos (em vez de 15)', SC.amort20)], [3426, 1100, 900, 1200, 1200, 1200], { size: 18 }),
  NOTE('O DSCR mínimo ocorre sempre em 2037, ano da renovação de 330 k€. O VAL não depende da taxa de juro (avaliação pelo FCFF).'),
  H2('11.1 Pontos de equilíbrio'),
  TBL([['Quebra de receitas face ao caso base que…', '(A) pessoal ajusta', '(B) pessoal fixo'],
    ['…anula o VAL', pct(BEV, 1), pct(1 - SF.be_val0, 1)],
    ['…leva o DSCR mínimo (2037) a 1,00x', pct(BED, 1), pct(1 - SF.be_dscr1, 1)],
    ['…torna a tesouraria negativa em algum ano', pct(BEC, 0), pct(BECF, 0)]], [5026, 2000, 2000]),
  SP(),
  P(['A conclusão relevante para o banco é a última linha: ', ['as receitas teriam de ficar ' + pct(BECF, 0) + ' abaixo do previsto, em todos os anos e sem qualquer ajuste de pessoal, para o hotel deixar de conseguir pagar a dívida com a tesouraria acumulada', { bold: true }], '. Com a gestão a ajustar o pessoal, essa margem sobe para ' + pct(BEC, 0) + '. O VAL e o DSCR de 2037 são mais sensíveis, mas uma quebra no rácio de um ano isolado é coberta pela tesouraria e pela conta de reserva proposta.']),
  P('As alavancas para reforçar a cobertura, caso o banco o pretenda, são conhecidas e estão quantificadas: um prazo de amortização de 20 anos eleva o DSCR mínimo para ' + xx(SC.amort20.dmin) + ' e o médio para ' + xx(SC.amort20.davg) + '; a renovação de 2037 pode ser financiada pela reserva de tesouraria; e a distribuição de dividendos fica bloqueada abaixo do DSCR acordado.'),
  SP());

// ---------- 11 AVALIAÇÃO
children.push(H1('12. Avaliação do projeto'),
  P('A avaliação segue a metodologia do plano de abril: fluxos de caixa livres para a empresa (FCFF) de 2027 a 2040, descontados a um WACC de 7,5%, e valor residual em 2040 com crescimento de 2,5% ao ano. O investimento já realizado (terreno e obra paga, ' + mE(B.inv0) + ') é considerado no momento inicial e o restante investimento nos fluxos de 2027.'),
  TBL([['Indicador', 'Valor'],
    ['VAL do projeto', mE(B.val)], ['TIR do projeto', pct(B.tir, 2)], ['WACC', '7,5%'], ['Crescimento na perpetuidade', '2,5%'],
    ['Valor residual em 2040', mE(B.tv)], ['Investimento total considerado (com terreno e pré-abertura)', mE(20335584)]], [5600, 3426]),
  SP(),
  P('Com a TIR (' + pct(B.tir, 1) + ') ligeiramente acima do custo do capital, o projeto remunera o investimento total, incluindo os 9,6 M€ de capitais próprios e terreno. Como em qualquer ativo imobiliário de longa duração, uma parte relevante do valor está no valor residual: o hotel continua a gerar fluxos muito para além de 2040. Para o banco, o ponto essencial é outro: a dívida é integralmente amortizada dentro do horizonte projetado, com os fluxos operacionais, sem depender do valor residual nem de qualquer venda do ativo.'),
  SP());

// ---------- 12 RISCOS
children.push(H1('13. Matriz de riscos e mitigantes'),
  TBL([['Risco', 'Avaliação', 'Mitigantes'],
    ['Conclusão da obra e derrapagem de custos', 'Moderado', '90% adjudicado; 56% pago; teto de 16,5 M€ no pedido acima do orçamento; controlo mensal de autos e trabalhos a mais; alvará prorrogado até 01/2028'],
    ['Atraso na abertura', 'Moderado', 'Carência de capital até 2028; tesouraria mínima de 0,57 M€; reserva de 5% na pré-abertura; um atraso de alguns meses afeta 2027, já negativo no plano'],
    ['Preço e procura', 'Elevado', 'Preço inclui pequeno-almoço e jantar; ocupação média de 61%, igual à do estudo de abril; operação profissional (Potentia) e experiência do grupo na hotelaria do Algarve; eventos atenuam a sazonalidade'],
    ['Custos com pessoal acima de 33%', 'Moderado', 'Objetivo a contratualizar com a gestora; equipas ajustadas à sazonalidade; teste de esforço com pessoal fixo apresentado (caso B)'],
    ['Taxa de juro', 'Baixo', 'Com +2 p.p. o DSCR médio mantém-se em ' + xx(SC['rate0.06'].davg) + '; possibilidade de cobertura de taxa'],
    ['Liquidez e IVA', 'Baixo', 'Linha de IVA dedicada de 0,4 M€; reembolsos de IVA pendentes de 0,26 M€'],
    ['Renovação de 2037', 'Baixo', 'Valor conhecido (330 k€), financiável com a tesouraria acumulada (' + mE(B.caixa[9]) + ' no fim de 2036)'],
    ['Concentração no acionista', 'Moderado', 'Subordinação dos créditos dos sócios; sem dividendos abaixo do DSCR acordado; acionista com o maior capital em risco']], [2300, 1100, 5626], { leftCols: [1, 2], size: 18 }),
  SP(),
  H1('14. Conclusão'),
  P('O Hotel Vale do Tempo é um projeto em fase final de construção, com a maior parte do investimento já realizada e paga pelo promotor. O financiamento agora pedido permite concluir e abrir um ativo hoteleiro de 5 estrelas com elevado valor de escassez, num mercado com procura internacional consolidada.'),
  P('A operação fica a cargo da Potentia Group, que gere o Hotel Alísios há 36 anos com margens superiores às assumidas neste plano e com uma equipa formada em operadores internacionais. O plano é prudente na ocupação, transparente nas alterações face ao estudo de abril e completo na identificação de riscos. No caso base, o hotel serve a dívida com folga média de ' + pct(davg - 1, 0) + ', mantém tesouraria positiva em todos os anos e reduz a dívida líquida para menos de 3,5x o EBITDA em 2031. O único ano mais apertado, 2037, resulta de um investimento planeado que pode ser pago com a tesouraria acumulada.'),
  P(['Com as garantias e os compromissos propostos (hipoteca, subordinação dos créditos dos sócios, conta de reserva e restrição a dividendos), ', ['o risco do banco fica protegido pelo valor do ativo, pela capacidade de geração de caixa da operação e pelo capital que o acionista já colocou no projeto', { bold: true }], '. Por estas razões, a Valeandro solicita a aprovação do financiamento de ' + mE(NEWF) + ' nas condições propostas.']),
  SP());

// ---------- ANEXOS
children.push(H1('Anexo A. Principais pressupostos'),
  TBL([['Pressuposto', 'Valor'],
    ['Período de projeção', '2027–2040 (14 anos); 2027 com 8 meses de operação'],
    ['Quartos', '43 (39 duplos e 4 suites); 2 pessoas por quarto'],
    ['Ocupação média anual', '61% a partir de 2028 (perfil mensal do plano de abril)'],
    ['Preços por noite', '+18% face ao plano de abril, com pequeno-almoço e jantar incluídos'],
    ['Ventilação para F&B', '15 € (pequeno-almoço) + 35 € (jantar) por pessoa e por noite'],
    ['Evolução de preços', 'Alojamento +3% (2028) e +4%/ano até 2032; complementares +3%/ano; constantes depois de 2032'],
    ['CMVMC', '5% do VN + custo direto de F&B do plano de abril + 40% dos jantares adicionais'],
    ['FSE', '18% do VN'],
    ['Pessoal', '2027: plano de abril + 200 k€; a partir de 2028: até 33% das receitas'],
    ['Fees de gestão', '2% das receitas (2027–2031); 5,5% (a partir de 2032)'],
    ['Amortizações', 'Obra, projeto e licenças 2%; FF&E 12,5%; equipamento de pré-abertura 20%'],
    ['IRC', '20%, com reporte de prejuízos'],
    ['Nova dívida', '8,2 M€ a 4,0%; carência até 2028; 15 anuidades de capital (2029–2043)'],
    ['Linha de IVA', '0,4 M€ em 2027, reembolsada em 2028'],
    ['Dívida existente', '2,36 M€ a 2,4%; reembolso 2029–2040'],
    ['Avaliação', 'FCFF; WACC 7,5%; crescimento na perpetuidade 2,5%']], [2800, 6226], { leftCols: [1] }),
  SP(),
  H1('Anexo B. Documentos de suporte'),
  BUL('Apresentação do plano de negócio (BP_Hotel_Vale_do_Tempo_2026-12, PPTX e PDF).'),
  BUL('Livro de cálculo com todas as fórmulas (BP_Hotel_Vale_do_Tempo_Calculos.xlsx): pressupostos, operação, pacote, amortizações, dívida, demonstração de resultados, tesouraria, avaliação, sensibilidade e ligação de cada número da apresentação à célula que o calcula.'),
  BUL('Mapa de controlo do investimento da obra (adjudicações, autos, trabalhos a mais e a menos, faturas e pagamentos).'),
  BUL('Estudo de viabilidade de abril de 2026 (Luck Consultores).'),
  BUL('Apresentação institucional da Potentia Group (2026).'),
  BUL('Documentação societária, licenciamento e alvará de construção (a anexar).'),
  BUL('Avaliação imobiliária independente do ativo (a anexar, se pedida pelo banco).'));

const doc = new Document({
  creator: 'Valeandro, Lda', title: 'Memória Descritiva – Hotel Vale do Tempo',
  styles: { default: { document: { run: { font: FONT, size: 22 } } },
    paragraphStyles: [
      { id: 'Heading1', name: 'Heading 1', basedOn: 'Normal', next: 'Normal', quickFormat: true, run: { font: HFONT, size: 32, bold: true, color: DK }, paragraph: { spacing: { before: 280, after: 160 }, keepNext: true, keepLines: true, outlineLevel: 0 } },
      { id: 'Heading2', name: 'Heading 2', basedOn: 'Normal', next: 'Normal', quickFormat: true, run: { font: HFONT, size: 25, bold: true, color: TERRA }, paragraph: { spacing: { before: 220, after: 100 }, keepNext: true, keepLines: true, outlineLevel: 1 } }] },
  numbering: { config: [{ reference: 'bul', levels: [{ level: 0, format: LevelFormat.BULLET, text: '•', alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 360, hanging: 260 } } } }, { level: 1, format: LevelFormat.BULLET, text: '–', alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 720, hanging: 260 } } } }] }] },
  sections: [{ properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 1440, bottom: 1300, left: 1440, right: 1440 } }, titlePage: true },
    headers: { default: new Header({ children: [new Paragraph({ alignment: AlignmentType.RIGHT, children: [run('Hotel Vale do Tempo · Memória descritiva · Confidencial', { size: 16, color: GREY })] })] }) },
    footers: { default: new Footer({ children: [new Paragraph({ alignment: AlignmentType.RIGHT, children: [run('Página ', { size: 16, color: GREY }), new TextRun({ children: [PageNumber.CURRENT], font: FONT, size: 16, color: GREY })] })] }) },
    children }] });
Packer.toBuffer(doc).then(b => { fs.writeFileSync('Memoria_Descritiva_Hotel_Vale_do_Tempo.docx', b); console.log('ok'); });
