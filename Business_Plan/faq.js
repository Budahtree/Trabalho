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
let qn = 0;
function INT(lines) { // nota interna
  return new Table({ width: { size: TW, type: WidthType.DXA }, columnWidths: [TW], rows: [new TableRow({ children: [new TableCell({ width: { size: TW, type: WidthType.DXA },
    borders: { top: border, bottom: border, right: border, left: { style: BorderStyle.SINGLE, size: 18, color: GREY } },
    shading: { type: ShadingType.CLEAR, color: 'auto', fill: 'EEF0F1' }, margins: { top: 80, bottom: 80, left: 160, right: 160 },
    children: [new Paragraph({ spacing: { after: 40 }, children: [run('Preparação interna (não enviar ao banco)', { bold: true, size: 18, color: GREY })] }),
      ...lines.map(l => new Paragraph({ spacing: { after: 40, line: 264 }, children: [run(l, { size: 19, color: '3A3F44' })] }))] })] })] });
}
function Q(q, ans, notes) {
  qn++;
  children.push(new Paragraph({ keepNext: true, spacing: { before: 200, after: 80 }, children: [run(qn + '. ' + q, { bold: true, color: DK, size: 23 })] }));
  (Array.isArray(ans) ? ans : [ans]).forEach((a, i, arr) => children.push(P(a, { keepNext: !!notes || i < arr.length - 1 })));
  if (notes) { children.push(INT(notes)); children.push(new Paragraph({ spacing: { after: 60 }, children: [] })); }
}
const SEC = t => children.push(H1(t));
const sx = S.cap, sf = S.fix;
const adrA28 = 3148526 / 9513, adrA32 = 3683330 / 9513;

// capa
children.push(
  new Paragraph({ spacing: { before: 2600, after: 120 }, children: [run('PERGUNTAS E RESPOSTAS', { size: 24, color: TERRA, bold: true, characterSpacing: 40 })] }),
  new Paragraph({ spacing: { after: 160 }, children: [new TextRun({ text: 'Hotel Vale do Tempo', font: HFONT, size: 64, bold: true, color: DK })] }),
  new Paragraph({ spacing: { after: 480 }, children: [run('Preparação para os Comités de Investimento e de Risco do Novo Banco', { size: 26, color: GREY })] }),
  new Paragraph({ border: { top: { style: BorderStyle.SINGLE, size: 12, color: TERRA, space: 12 } }, spacing: { after: 120 }, children: [run('Como usar este documento', { size: 26, bold: true })] }),
  P('Reúne as perguntas mais prováveis de um comité de crédito exigente sobre o pedido de ' + mE(NEWF) + ' e a resposta recomendada para cada uma, com os números do plano de negócio (versão com preços +18% face a abril, pequeno-almoço e jantar incluídos e pessoal até 33% das receitas).'),
  P('As caixas cinzentas "Preparação interna" são só para a equipa: indicam pontos fracos, documentos a preparar e decisões a tomar antes da reunião. Não devem ser enviadas ao banco.'),
  new Paragraph({ spacing: { before: 1400, after: 60 }, children: [run('Valeandro, Lda · ' + TODAY + ' · Documento interno e confidencial', { size: 22, color: GREY })] }),
  BR());

SEC('A. Pedido e estrutura de financiamento');
Q('Porque precisam de 8,6 M€, se o estudo de abril de 2026 previa apenas 3,5 M€ de investimento em 2026–2027?',
  ['O estudo de abril estimava a obra e o mobiliário em 11,2 M€ (sem terreno) e não incluía a pré-abertura. Hoje 90% da obra está adjudicada e o CAPEX passou a refletir contratos reais: 16,48 M€. A estes somam-se 2,29 M€ de pré-abertura, orçamentados rubrica a rubrica, e 0,4 M€ para financiar o IVA da obra até ao reembolso.',
   'O pedido é a diferença exata entre as aplicações (19,19 M€) e as fontes já asseguradas (10,59 M€). Não há folga escondida nem outra necessidade de fundos.']);
Q('O custo da obra subiu cerca de 47% face a abril. Como garantem que não volta a subir?',
  ['O valor de abril era uma estimativa de projeto; o atual resulta de adjudicações. Só 10% do CAPEX (1,71 M€) está por adjudicar, em rubricas de menor complexidade (acabamentos, equipamento e arranjos). Os trabalhos a mais e a menos são aprovados um a um pelo dono de obra, com controlo mensal de autos e faturas, e o pedido foi calculado com um teto de 16,5 M€.',
   'Qualquer excesso acima do teto é responsabilidade do promotor e não do banco.'],
  ['O mapa de controlo está hoje em cerca de 16,61 M€ (margem negativa de 0,11 M€ face aos 16,5 M€). A apresentação usa 16,48 M€. Preparar a explicação: poupanças em curso nas rubricas por adjudicar ou compromisso escrito do acionista de cobrir a diferença.',
   'Confirmar com os sócios a frase "excesso a cargo do promotor" antes de a usar; é provável que o banco a transforme numa obrigação contratual (cost overrun undertaking).']);
Q('Qual é o contributo real dos acionistas?',
  'Os acionistas já colocaram ' + mE(EQ) + ' em capitais próprios (2,87 M€ diretos, 4,5 M€ via Alísios II e 0,68 M€ via Winds) e o terreno, entregue em espécie (' + mE(LAND) + '). No total, ' + mE(EQ + LAND) + ', ou ' + pct((EQ + LAND) / (TOTUSE + LAND), 0) + ' do investimento total. É mais do que o novo financiamento pedido.');
Q('Os 4,5 M€ da CGD são, na prática, dívida. Não há risco de a Alísios II precisar de retirar fundos do projeto para pagar esse empréstimo?',
  ['O empréstimo foi contraído e é servido pela Alísios II, que tem atividade e receitas próprias (Hotel Alísios). Os fundos entraram na Valeandro como capitais próprios e prestações suplementares, e propomos que o seu reembolso fique subordinado ao serviço da dívida do Novo Banco. A Valeandro não tem qualquer obrigação perante a CGD.'],
  ['O banco vai pedir as contas da Alísios II e o plano de reembolso do empréstimo CGD. Ter à mão: últimas contas aprovadas, mapa da dívida e DSCR da Alísios II.',
   'Confirmar se a Valeandro prestou alguma garantia ao empréstimo da CGD. Se sim, tem de ser revelada.']);
Q('Haverá outros financiamentos no futuro?',
  'Não. O plano fecha com este pedido. O financiamento existente de 2,36 M€ mantém as suas condições e não está prevista nova dívida, nem na CGD nem noutra instituição. A tesouraria gerada a partir de 2028 financia a operação e a renovação de 2037.');
Q('Porque pedem carência de capital até 2028 e um prazo de 15 anos?',
  ['A carência cobre 2027, um ano de apenas 8 meses de operação e com 1,33 M€ de gastos de pré-abertura, e 2028, o primeiro ano completo. A amortização começa em 2029, quando o hotel já está em velocidade de cruzeiro.',
   'Quinze anos é um prazo ajustado a um ativo hoteleiro com vida útil de mais de 40 anos. Com 20 anos, o DSCR mínimo subiria de ' + xx(sx.base.dmin) + ' para ' + xx(sx.amort20.dmin) + ' e o médio de ' + xx(sx.base.davg) + ' para ' + xx(sx.amort20.davg) + '. Estamos disponíveis para discutir essa opção.']);

SEC('B. Obra e licenciamento');
Q('Quando abre o hotel e o que acontece se houver atraso?',
  ['A conclusão da obra foi comunicada às entidades para a última semana de abril de 2027 e a abertura está prevista para maio. O alvará de construção foi prorrogado até 14/01/2028, pelo que um atraso não põe em causa o licenciamento.',
   'Financeiramente, um atraso de alguns meses afeta 2027, que já está em carência de capital. Num cenário de arranque lento (receitas 20% abaixo em 2027, 10% em 2028 e 5% em 2029), a tesouraria mantém-se positiva (mínimo de 131 k€) e o DSCR de 2029 é de 1,21x.'],
  ['Ter o cronograma atualizado da Oreco e o caminho crítico até à licença de utilização. É a pergunta mais provável sobre a obra.',
   'A tesouraria no cenário de arranque lento fica apertada (131 k€): preparar a resposta sobre quem cobre um atraso maior (acionista ou linha de apoio).']);
Q('Qual a solidez do empreiteiro e que garantias existem?',
  'O empreiteiro geral é a Oreco. O dono de obra retém garantias contratuais sobre os pagamentos (cerca de 416 k€ retidos) e os autos são validados em obra pela fiscalização antes de serem aprovados.',
  ['Confirmar se existem garantias bancárias de boa execução ou seguro-caução da Oreco e o seu valor. Juntar o contrato de empreitada (regime de preço, penalidades por atraso).']);
Q('Há algum processo ambiental ou de licenciamento pendente?',
  'O projeto tem um processo de avaliação de impacte ambiental e auditoria ambiental em acompanhamento, com as correções pedidas a ser tratadas pela equipa do projeto. Não há conhecimento de qualquer impedimento à conclusão ou à abertura.',
  ['Confirmar o estado das correções da auditoria ambiental e dos prazos em curso (AIA 3550) antes da reunião. Se houver condicionantes, é melhor revelá-las do que o banco as descobrir.']);

SEC('C. Mercado, preços e procura');
Q('Os preços estão 18% acima do estudo de abril. Não é otimista?',
  ['Não é um aumento do preço do quarto: é uma mudança de produto. O preço passa a incluir pequeno-almoço e jantar para duas pessoas, cerca de 100 € por noite. Retirando esse valor, o preço médio do quarto fica abaixo do estudo de abril: ' + eur(adrl[1]) + ' em 2028 contra ' + eur(adrA28) + ' em abril (−' + pct(1 - adrl[1] / adrA28, 0) + ') e ' + eur(adrl[5]) + ' em 2032 contra ' + eur(adrA32) + ' (−' + pct(1 - adrl[5] / adrA32, 0) + ').',
   'Na prática, o hóspede paga mais por noite mas recebe mais, e o componente de alojamento é mais prudente do que no estudo original.']);
Q('A ocupação de 61% é realista logo a partir do segundo ano?',
  ['A ocupação é a do estudo de abril: média anual de 61%, com 30% em janeiro e dezembro e 89% em agosto. Para um hotel de 43 quartos de 5 estrelas no Algarve, com oferta de eventos, é um pressuposto moderado.',
   'Testámos o risco: com um arranque mais lento (−20%, −10% e −5% nas receitas de 2027 a 2029), a tesouraria mantém-se positiva. E com receitas 10% abaixo em todos os anos e sem ajuste de pessoal, o hotel continua a pagar a dívida, com DSCR médio de ' + xx(sf['rev0.9'].davg) + ' e tesouraria positiva em todos os anos.'],
  ['O plano não tem curva de arranque própria (2027 tem 68% de ocupação por ser de maio a dezembro). É um ponto fraco: ter dados de ocupação de hotéis comparáveis no Algarve (rurais ou boutique de 5 estrelas) e da Potentia no Hotel Alísios.']);
Q('Como vão vender o hotel? Quem é o cliente?',
  'O cliente-alvo é o turista internacional de rendimento elevado que procura privacidade e autenticidade, mas com acesso rápido à costa, e o segmento de eventos (casamentos e reuniões). A venda é feita pela gestora, com canais diretos, agências online, operadores de luxo e a equipa comercial de eventos, apoiada no orçamento de marketing da pré-abertura (327 k€).',
  ['Preparar um resumo do plano comercial da Potentia (canais, peso esperado de cada um, comissões, pré-vendas e reservas de eventos para 2027). Contratos de casamentos já assinados para 2027 são o melhor argumento.']);
Q('Quem são os concorrentes e porque é que o hotel se diferencia?',
  'A maior parte da oferta de 5 estrelas do Algarve está no litoral e em unidades de grande dimensão. A oferta de hotéis rurais de luxo com esta escala (43 quartos em mais de 6 hectares) é escassa, e o licenciamento de nova oferta em solo rural é longo e restritivo. O hotel combina o sossego do Barrocal com a proximidade às praias, ao golfe e ao aeroporto de Faro.',
  ['Preparar um quadro de 4 a 6 unidades comparáveis, com preço médio, ocupação e classificação (fontes públicas ou estudos de mercado). Sem esta comparação, os argumentos são só qualitativos.']);
Q('Como lidam com a sazonalidade do Algarve?',
  'O plano já assume a sazonalidade (30% a 40% de ocupação no inverno). Os eventos (75 casamentos e 100 reuniões por ano), concentrados na primavera e no outono, e o limite de 33% no pessoal, que obriga a dimensionar as equipas por época, reduzem o impacto dos meses baixos.');

SEC('D. Custos e gestão');
Q('Como é possível manter os gastos com pessoal em 33% das receitas, se o estudo de abril previa 73 colaboradores?',
  ['Em 2027 mantemos o quadro do estudo de abril e ainda acrescentamos 200 k€. A partir de 2028, o limite de 33% é um objetivo de gestão: equipas dimensionadas à ocupação de cada mês, contratos sazonais, polivalência e gestão profissional. Em 2028 isso corresponde a ' + mE(B.pes[1]) + ', cerca de 4% abaixo do valor base do estudo de abril para esse ano.',
   'Mesmo que o objetivo não seja atingido e o pessoal fique ao nível do caso base com receitas 10% abaixo, a tesouraria mantém-se positiva em todos os anos.'],
  ['É uma das perguntas mais difíceis. O limite de 33% fica cerca de 17% abaixo do estudo de abril mais o reforço de 200 k€. Ter um quadro de pessoal da Potentia por departamento e por época que demonstre o valor, ou admitir que é um objetivo e mostrar o caso B dos testes de esforço.',
   'Confirmar se a Potentia aceita contratualizar este objetivo.']);
Q('Quem é a Potentia Group e qual a relação com os acionistas? Os fees de gestão são a preços de mercado?',
  ['A Potentia Group é a plataforma de investimento e gestão hoteleira do grupo dos acionistas, que opera o Hotel Alísios há 36 anos (117 chaves, margem EBITDA na ordem dos 40%). É uma parte relacionada, e isso é uma vantagem para o banco: o gestor é o próprio dono, com o capital em risco no projeto, e não tem incentivo a retirar valor do ativo através de fees.',
   'Os fees são de 2% das receitas nos primeiros cinco anos (2027 a 2031) e de 5,5% a partir de 2032, dentro dos valores de mercado para contratos de gestão hoteleira. O escalonamento alivia precisamente os anos em que o serviço da dívida começa. Estamos disponíveis para subordinar a parte dos fees acima de 2% ao serviço da dívida.'],
  ['A disponibilidade para subordinar os fees acima de 2% é um compromisso novo: confirmar com os sócios antes de a oferecer.',
   'Ter o contrato de gestão (prazo, saída, indicadores de desempenho) e a apresentação institucional da Potentia. Atenção: a apresentação da Potentia indica 12,8 M€ de investimento no Vale do Tempo, o valor do estudo de abril; o plano atual é de 18,77 M€. Corrigir antes de a entregar ao banco.']);
Q('Que experiência tem a equipa de gestão?',
  'A equipa de direção da Potentia vem de grandes plataformas hoteleiras e de investimento: o CEO (Sérgio Leandro) foi SVP de Operações da Highgate Portugal e participou no Project Crow (850 M€, 18 hotéis); o CFO (José Silva Pais) tem mais de 30 anos em finanças, na Highgate, NAU e Cabelte; o diretor técnico (Pedro Delgado) liderou mais de 100 M€ de CAPEX; e a diretora de receita (Mafalda Leandro) tem 10 anos de gestão de receita em Londres. Aplicam um modelo de gestão com reporting segundo o USALI, ao nível dos grandes operadores.');
Q('A Potentia está a crescer e a procurar novos hotéis. Isso não vai desviar a atenção do Vale do Tempo?',
  'O crescimento é disciplinado: 1 a 2 novos ativos por ciclo de 24 meses. O Vale do Tempo é o projeto de referência da plataforma e o primeiro resort de luxo de nova geração do grupo; o seu sucesso é a base do crescimento. A escala traz benefícios diretos ao hotel: compras centralizadas (Winds), sistemas, formação e equipas partilhadas.',
  ['Ter uma resposta clara sobre quem fica dedicado ao Vale do Tempo (diretor de hotel, diretor comercial) e quem acompanha a partir da Potentia.']);
Q('A manutenção prevista (330 k€ em 2037) não é baixa para um hotel de 5 estrelas?',
  ['A manutenção corrente está incluída nos FSE (18% do volume de negócios); os 330 k€ são a renovação de 2037. Se o banco preferir uma reserva anual para renovação de FF&E, testámos 2% e 3% das receitas a partir de 2029: o DSCR mínimo fica em ' + xx(1.173) + ' e ' + xx(1.128) + ', respetivamente, e deixa de haver o ano de 2037 com 1,02x, porque o investimento fica distribuído ao longo dos anos.',
   'Estamos disponíveis para constituir uma reserva de FF&E se o banco o considerar adequado.'],
  ['A reserva de 2% a 3% reduz o VAL (cerca de −1,2 M€ a −1,8 M€) e a tesouraria acumulada em 2040 (4,4 M€ e 3,8 M€). Não oferecer antes de o banco pedir; usar como contrapartida para afastar outras exigências.']);
Q('Os FSE a 18% das receitas chegam para energia, lavandaria, comissões e manutenção?',
  'É o rácio do estudo de abril, aplicado a receitas mais altas: em 2032 corresponde a ' + mE(0.18 * rev[5]) + ' por ano, cerca de 20 k€ por quarto. Uma parte das comissões e dos custos diretos de F&B está também no CMVMC.',
  ['Ter a decomposição dos FSE do estudo de abril. Comissões de agências online (15–20% das reservas por esses canais) são o ponto a confirmar.']);

SEC('E. Rácios financeiros e avaliação');
Q('O DSCR de 2037 é 1,02x. Um covenant típico é 1,20x. Como respondem?',
  ['2037 é o único ano abaixo de 1,20x e por uma razão conhecida: a renovação de 330 k€. Sem ela, o DSCR desse ano é ' + xx(dscr37x) + '. No fim de 2036 o hotel terá ' + mE(B.caixa[9]) + ' em tesouraria, mais de 11 vezes o valor da renovação.',
   'Propomos que o DSCR contratual seja calculado excluindo a renovação, que é paga com a tesouraria acumulada. De 2029 a 2036 o DSCR mínimo é ' + xx(dmin36) + ' e a média de 2029 a 2040 é ' + xx(davg) + '.'],
  ['Se o banco exigir 1,20x em todos os anos sem exceções, as alavancas são: prazo de 20 anos (DSCR mínimo de ' + xx(sx.amort20.dmin) + '), reserva anual de FF&E em vez da renovação concentrada em 2037 (mínimo de 1,17x com 2%) ou ambas.']);
Q('A dívida líquida/EBITDA de 6,7x em 2028 é elevada. Porque devemos aceitar?',
  'É o pico, no primeiro ano completo e ainda em carência, típico de um projeto hoteleiro novo. O rácio desce todos os anos: ' + xx(nd[3]) + ' em 2030, ' + xx(nd[4]) + ' em 2031, ' + xx(nd[7]) + ' em 2034, e o hotel passa a ter caixa líquida em 2037. O banco é reembolsado sem depender de refinanciamento.');
Q('O VAL é de apenas 0,10 M€. O projeto cria valor?',
  ['A TIR (' + pct(B.tir, 1) + ') supera o custo do capital (7,5%): o projeto remunera os 20,3 M€ de investimento total, incluindo o capital dos acionistas. Para o banco, o indicador relevante é a capacidade de reembolso, e essa não depende do VAL: a dívida é paga com os fluxos da operação.',
   'O VAL é um indicador para o acionista, e o acionista decidiu investir. Já colocou 9,6 M€ no projeto.'],
  ['Com WACC de 8,0% o VAL é de −1,54 M€ e com 8,5% de −2,91 M€ (a TIR mantém-se em 7,6%). Se o banco usar o WACC de abril (8,0% a 8,7%), o VAL fica negativo. Não defender o VAL; defender o DSCR, a tesouraria e o capital próprio.']);
Q('Uma grande parte do valor do projeto está no valor residual. Isso não é um problema?',
  'É normal num ativo imobiliário de longa duração: o hotel continua a gerar fluxos muito para lá de 2040. Mas o reembolso da dívida não depende do valor residual nem de qualquer venda do ativo. A dívida é amortizada até 2043 com os fluxos operacionais, e em 2040 o hotel tem ' + mE(B.caixa[13]) + ' em tesouraria acumulada.');
Q('A taxa de 4% é realista? E se as taxas subirem?',
  'A taxa de 4% é um pressuposto a negociar. Com +1 p.p. (5%) o DSCR médio desce para ' + xx(sx['rate0.05'].davg) + ' e com +2 p.p. (6%) para ' + xx(sx['rate0.06'].davg) + '; a tesouraria mantém-se positiva em todos os anos. Estamos disponíveis para avaliar uma cobertura de taxa de juro.');
Q('Qual é o ponto de rutura do plano?',
  ['Com o pessoal a ajustar-se ao limite de 33%, as receitas teriam de ficar ' + pct(1 - sx.be_cash0, 0) + ' abaixo do previsto, em todos os anos, para a tesouraria ficar negativa. Com o pessoal fixo, ' + pct(1 - sf.be_cash0, 0) + '.',
   'O VAL anula-se com uma quebra de ' + pct(1 - sx.be_val0, 1) + ' e o DSCR de 2037 desce abaixo de 1,00x com uma quebra de ' + pct(1 - sx.be_dscr1, 1) + ', mas um rácio abaixo de 1,00x num ano isolado é coberto pela tesouraria acumulada.'],
  ['Não esconder: o VAL e o DSCR de 2037 são muito sensíveis. A defesa é a tesouraria acumulada e o capital próprio.']);
Q('A tesouraria inicial de 918 k€ está confirmada?',
  'É o saldo teórico em dezembro de 2026 (fontes menos pagamentos). Será confirmado com o extrato bancário e o mapa de pagamentos da responsável financeira antes da decisão.',
  ['Confirmar o valor real antes da reunião. Se for mais baixo, a tesouraria de 2027 (572 k€) desce na mesma proporção.']);
Q('Como está tratado o IVA da obra?',
  'O IVA da obra é financiado por uma linha dedicada de 0,4 M€, utilizada em 2027 e reembolsada em 2028 com os reembolsos de IVA da AT. Já foram recebidos 177 k€ de reembolsos e estão pendentes cerca de 0,26 M€.');

SEC('F. Garantias, governação e cenário de incumprimento');
Q('Que garantias oferecem?',
  ['Hipoteca sobre o imóvel (terreno, edifícios e benfeitorias); subordinação do reembolso das prestações suplementares e dos créditos dos sócios ao serviço da dívida; domiciliação das receitas no Novo Banco; restrição a dividendos abaixo do DSCR acordado; e seguros com o banco como beneficiário.'],
  ['É provável que o banco peça também aval pessoal ou garantia da Alísios II. Decidir antes da reunião até onde os sócios estão dispostos a ir.', 'Não oferecer conta de reserva do serviço da dívida (DSRA) nem reporte trimestral: só se o banco pedir. A DSRA obriga a manter cerca de 0,55 M€ imobilizados em caixa.']);
Q('Qual o valor do imóvel? Qual o rácio entre a dívida e o valor da garantia?',
  'O investimento total no ativo é de ' + mE(20335584) + ' (com terreno e pré-abertura). A exposição total ao banco, de ' + mE(EXPO) + ', representa ' + pct(EXPO / 20335584, 0) + ' desse investimento. Estamos disponíveis para uma avaliação independente do ativo, concluído e em funcionamento.',
  ['O banco vai usar o valor de avaliação, não o custo. Um hotel por abrir pode ser avaliado abaixo do custo. Ponderar encomendar já a avaliação (valor atual e valor após conclusão).']);
Q('O que acontece se o hotel não atingir os objetivos?',
  ['Há várias linhas de defesa antes do incumprimento: a tesouraria acumulada, a suspensão de dividendos, a redução dos fees de gestão subordinados e o ajuste dos custos operacionais. Os acionistas, que têm mais capital em risco do que o banco, têm todo o interesse em proteger o ativo.',
   'No limite, o banco tem como garantia um hotel de 5 estrelas novo, licenciado e em funcionamento, num segmento com oferta escassa, o que facilita a venda ou a entrada de um novo operador.']);
Q('Que informação vão reportar ao banco?',
  'As contas anuais e a informação habitual exigida pelo banco nos contratos de financiamento. A domiciliação das receitas no Novo Banco dá ao banco visibilidade direta sobre a atividade do hotel.', ['Não propor reporte trimestral nem relatórios mensais da obra por iniciativa própria; se o banco pedir, negociar uma periodicidade semestral.']);

// lista final
children.push(H1('G. Documentos a ter prontos para a reunião'),
  BUL('Apresentação, memória descritiva e livro Excel de cálculo do plano de negócio.'),
  BUL('Mapa de controlo do investimento atualizado (explicar a diferença entre 16,61 M€ e 16,48 M€).'),
  BUL('Contrato de empreitada com a Oreco, cronograma atualizado e garantias de boa execução.'),
  BUL('Alvará de construção prorrogado e estado do processo ambiental.'),
  BUL('Contas da Valeandro e da Alísios II; mapa do empréstimo da CGD.'),
  BUL('Contrato de gestão com a Potentia e plano de pessoal por departamento e época.'),
  BUL('Plano comercial e reservas de eventos já confirmadas para 2027.'),
  BUL('Quadro de hotéis comparáveis (preço médio, ocupação, classificação).'),
  BUL('Extrato bancário que confirme a tesouraria de partida.'),
  BUL('Avaliação imobiliária independente, se for encomendada.'));

const doc = new Document({
  creator: 'Valeandro, Lda', title: 'Perguntas e respostas – Hotel Vale do Tempo',
  styles: { default: { document: { run: { font: FONT, size: 22 } } },
    paragraphStyles: [
      { id: 'Heading1', name: 'Heading 1', basedOn: 'Normal', next: 'Normal', quickFormat: true, run: { font: HFONT, size: 30, bold: true, color: TERRA }, paragraph: { spacing: { before: 320, after: 120 }, keepNext: true, keepLines: true, outlineLevel: 0 } }] },
  numbering: { config: [{ reference: 'bul', levels: [{ level: 0, format: LevelFormat.BULLET, text: '•', alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 360, hanging: 260 } } } }] }] },
  sections: [{ properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 1440, bottom: 1300, left: 1440, right: 1440 } }, titlePage: true },
    headers: { default: new Header({ children: [new Paragraph({ alignment: AlignmentType.RIGHT, children: [run('Hotel Vale do Tempo · Perguntas e respostas · Documento interno', { size: 16, color: GREY })] })] }) },
    footers: { default: new Footer({ children: [new Paragraph({ alignment: AlignmentType.RIGHT, children: [run('Página ', { size: 16, color: GREY }), new TextRun({ children: [PageNumber.CURRENT], font: FONT, size: 16, color: GREY })] })] }) },
    children }] });
Packer.toBuffer(doc).then(b => { fs.writeFileSync('FAQ_Banco_Hotel_Vale_do_Tempo.docx', b); console.log('ok', qn); });
