import json
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter as L
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.comments import Comment

import os
JS=int(os.environ.get('JS','0'))
PF=1.18 if JS else 1.15; PFP=round((PF-1)*100); PFS=f'{PF:.2f}'.replace('.',',')
M=json.load(open('model_js.json' if JS else 'model.json')); SC=json.load(open('scen_js.json' if JS else 'scen.json'))
MAIN=int(os.environ.get('MAIN','0'))  # 1 = versão pacote usada na apresentação (mantém a folha Diapositivos)
OUT='BP_Hotel_Vale_do_Tempo_Calculos_Pacote.xlsx' if (JS and not MAIN) else 'BP_Hotel_Vale_do_Tempo_Calculos.xlsx'
YEARS=list(range(2027,2041)); C0=3; CN=C0+len(YEARS)-1; NOTE=CN+1
YC=[L(C0+i) for i in range(len(YEARS))]
F='Arial'
OLIVE='3F4A2E'; TERRA='A8573A'; SAND='F2EFE8'; INFILL='FFF8DC'
f_norm=Font(name=F,size=10); f_bold=Font(name=F,size=10,bold=True); f_in=Font(name=F,size=10,color='0000FF')
f_link=Font(name=F,size=10,color='008000'); f_head=Font(name=F,size=10,bold=True,color='FFFFFF')
f_title=Font(name=F,size=14,bold=True,color=OLIVE); f_sub=Font(name=F,size=10,italic=True,color=TERRA)
f_sec=Font(name=F,size=11,bold=True,color=OLIVE); f_note=Font(name=F,size=9,color='555555')
fill_head=PatternFill('solid',fgColor=OLIVE); fill_in=PatternFill('solid',fgColor=INFILL); fill_tot=PatternFill('solid',fgColor=SAND)
thin=Side(style='thin',color='BBBBBB'); b_top=Border(top=Side(style='thin',color='333333'))
EUR='#,##0;-#,##0;"–"'; EUR2='#,##0.00;-#,##0.00;"–"'; PCT='0.0%'; PCT2='0.00%'; X='0.00"x"'; FAC='0.00'

wb=Workbook(); wb.remove(wb.active)
def sheet(name,title,sub,widths):
    ws=wb.create_sheet(name); ws.sheet_view.showGridLines=False
    ws['A1']=title; ws['A1'].font=f_title; ws['A2']=sub; ws['A2'].font=f_sub
    for k,w in widths.items(): ws.column_dimensions[k].width=w
    return ws
def q(s): return "'"+s+"'!"
def cell(ws,ref,v,font=f_norm,fmt=None,fill=None,wrap=False,align=None):
    c=ws[ref]; c.value=v; c.font=font
    if fmt: c.number_format=fmt
    if fill: c.fill=fill
    if wrap or align: c.alignment=Alignment(wrap_text=wrap,vertical='top',horizontal=align)
    return c
def header(ws,row,labels,start=1):
    for i,t in enumerate(labels):
        c=ws.cell(row=row,column=start+i,value=t); c.font=f_head; c.fill=fill_head
        c.alignment=Alignment(horizontal='center' if i else 'left',vertical='center',wrap_text=True)
def name(n,ref): wb.defined_names[n]=DefinedName(n,attr_text=ref)

# ---------------- Leia-me
ws=sheet('Leia-me','Hotel Vale do Tempo – Plano de Negócio: memória de cálculo'+(' – versão com pacote (pequeno-almoço e jantar)' if JS else ''),('Versão alternativa: o preço do quarto inclui pequeno-almoço e jantar por pessoa (sem apresentação associada)' if (JS and not MAIN) else 'Suporte de todos os números da apresentação BP_Hotel_Vale_do_Tempo_2026-12 (versão de 23/12/2026)'),{'A':4,'B':28,'C':100})
rows=[('sec','O que é este ficheiro'),
('t','Este livro reproduz, com fórmulas, todos os cálculos do plano de negócio apresentado ao Novo Banco. Cada número da apresentação tem origem numa célula deste ficheiro (ver folha Diapositivos). Se alterar um pressuposto, todas as folhas recalculam.'),
('sec','Como está organizado'),
('k','Pressupostos','Todos os valores de entrada (preços, custos, investimento, dívida, taxas). É a única folha que deve ser editada.'),
('k','Dados_Abril','Valores anuais do plano de abril de 2026 (Luck Consultores) que servem de base: vendas, alojamento, CMVMC, FSE, pessoal; preços por noite e ocupação.'),
('k','Investimento','Custo do projeto, pré-abertura, fontes já asseguradas e cálculo do pedido ao Novo Banco.'),
('k','Operação','Receitas e custos operacionais 2027-2040 até ao EBITDA, com o ajuste de preços e o reforço de pessoal.'),
('k','Amortizações','Quadro de amortizações por classe de ativo.'),
('k','DR','Demonstração de resultados: EBIT, juros, reporte de prejuízos, IRC e resultado líquido.'),
('k','Dívida','Mapas dos três financiamentos (existente, nova tranche, linha de IVA), serviço da dívida e DSCR.'),
('k','Tesouraria','Fluxos de caixa anuais e saldo de tesouraria.'),
('k','Avaliação','Free cash flow to firm (FCFF), desconto ao WACC, valor da perpetuidade, VAL e TIR.'),
('k','Sensibilidade','Cenários de receitas e de preços, ponto de equilíbrio do VAL e grelha WACC × crescimento (esta última em fórmulas).'),
('k','Comparativo','Evolução do VAL, TIR e DSCR entre a primeira versão e a versão atual, passo a passo.'),
('k','Diapositivos','Ligação de cada número da apresentação à célula que o calcula.'),
('sec','Convenções de cor'),
('k','Azul em fundo amarelo','Valor de entrada (pressuposto ou dado de origem). Pode ser alterado.'),
('k','Preto','Fórmula calculada neste ficheiro.'),
('k','Verde','Ligação a outra folha.'),
('k','Valores em euros','Sem IVA, salvo indicação em contrário. Anos civis; 2027 tem 8 meses de operação (maio a dezembro).'),
('sec','Pressupostos principais desta versão'),
('t',f'Preços por noite +{PFP}% face ao plano de abril (só alojamento; restauração, bar e eventos mantêm os valores de abril). Gastos com pessoal +200 000 € por ano (133 333 € em 2027). Fees de gestão da Potência de 2% do total das receitas de 2027 a 2031 e 5,5% a partir de 2032. CAPEX da obra de 16,48 M€ (o mapa de controlo prevê 16,61 M€; a apresentação usa 16,48 M€ por decisão do promotor). WACC de 7,5% constante e crescimento na perpetuidade de 2,5%.'),
]+([('sec','Pacote incluído no preço do quarto (esta versão)'),
('t',f'O preço do quarto (+{PFP}% face a abril) passa a incluir, por pessoa e por noite, pequeno-almoço e jantar. O tratamento de spa fica dentro do alojamento, sem ventilação nem custo próprio. Densidade média de 2 pessoas por quarto (mínimo indicado pelo promotor). Cálculos na folha Pacote.'),
('t','Ventilação indicada pelo promotor: 15 € de pequeno-almoço e 35 € de jantar por pessoa saem do alojamento e passam para F&B. A receita total não muda com a ventilação.'),
('t','A receita total não muda: os valores ventilados saem só do alojamento e entram na receita de F&B. As receitas complementares de abril (restaurante, bar, minibar e eventos) mantêm-se. O custo adicional dos jantares incluídos aplica-se aos 60% de hóspedes que o plano de abril não previa no restaurante.'),
('t','Pressupostos a validar (células a azul na folha Pacote): custo do jantar de 40% da ventilação; pequeno-almoço sem custo adicional (já no plano de abril).'),
('t','Gastos com pessoal: em 2027 mantém-se o valor do plano; a partir de 2028 ficam limitados a 33% do total da receita (Pressupostos, PES_MAX).'),
('k','Pacote','Quartos-noite, hóspedes, ventilação, efeito na receita e nos custos diretos e repartição das receitas por departamento.')] if JS else [])+[
('sec','Simplificações do modelo (a ter presente)'),
('t','1. O IRC na avaliação (FCFF) é calculado sobre o EBIT de cada ano, sem reporte de prejuízos; na DR e na tesouraria o reporte é considerado, sem o limite de 65% do lucro tributável previsto no CIRC.'),
('t','2. O IVA da obra é tratado só através da linha de IVA de 0,4 M€ (usada em 2027 e reembolsada em 2028). Não há outras variações de fundo de maneio.'),
('t','3. Não há derrama municipal nem estadual nem tributação autónoma.'),
('t','4. Após 2032 (ano cruzeiro) as receitas e os custos mantêm-se constantes em termos nominais; a perpetuidade cresce 2,5% ao ano a partir de 2040.'),
('t','5. O FF&E (mobiliário e equipamento) é amortizado a 12,5% até ficar totalmente amortizado (agosto de 2035). A única renovação prevista é o CAPEX de manutenção de 330 k€ em 2037.'),
('t','6. Os juros são calculados sobre o saldo em dívida no início de cada ano; a nova tranche é usada por inteiro em 2027.'),
('sec','Correção feita nesta versão'),
('t','Ao preparar este ficheiro detetou-se que o FF&E continuava a ser amortizado depois de totalmente amortizado (de 2035 a 2040). Corrigido (valores antes dos fees de gestão): o VAL passa de 1,29 M€ para 0,99 M€, a TIR de 8,2% para 8,1% e o DSCR mínimo de 1,14x para 1,11x. A apresentação foi atualizada com os valores corrigidos.'),
]
if JS and not MAIN:
    rows=[t for t in rows if not (t[0]=='k' and t[1]=='Diapositivos')]
    rows[1]=('t','Versão alternativa do plano de negócio em que o preço de cada quarto vendido inclui pequeno-almoço e jantar por pessoa. Todos os cálculos estão em fórmulas: se alterar um pressuposto, todas as folhas recalculam. A apresentação ao banco não usa esta versão.')
r=4
for t in rows:
    if t[0]=='sec': r+=1; cell(ws,f'A{r}',t[1],f_sec)
    elif t[0]=='t': ws.merge_cells(f'B{r}:C{r}'); cell(ws,f'B{r}',t[1],wrap=True); ws.row_dimensions[r].height=15*max(1,len(t[1])//120+1)
    else: cell(ws,f'B{r}',t[1],f_bold); cell(ws,f'C{r}',t[2],wrap=True)
    r+=1
cell(ws,f'B{r+1}','Exemplo de célula de entrada',f_in,EUR,fill_in); cell(ws,f'C{r+1}',1000000,f_in,EUR,fill_in)

# ---------------- Pressupostos
ws=sheet('Pressupostos','Pressupostos','Valores de entrada do modelo. Altere apenas as células a azul; o resto do livro recalcula.',{'A':52,'B':16,'C':10,'D':95})
header(ws,4,['Pressuposto','Valor','Unidade','Fonte / explicação'])
P=[('sec','Operação'),
('FATOR_PRECO','Preços por noite face ao plano de abril',PF,FAC,'fator',f'Decisão do promotor (23/12/2026): preços de abril +{PFP}%. Aplica-se só às receitas de alojamento.'),
('FATOR_CENARIO','Fator de cenário sobre todas as receitas',1,FAC,'fator','1 = caso base. Para reproduzir os cenários da folha Sensibilidade, use 0,9 / 1,1 / 1,2. Os custos variáveis acompanham; o pessoal não.'),
('MESES_2027','Meses de operação em 2027',8,'0','meses','Abertura prevista em maio de 2027.'),
('PCT_CMV','CMVMC – consumíveis de hotel',0.05,PCT,'% do VN','Plano de abril: consumíveis = 5% do volume de negócios. Acresce o custo direto de F&B de abril (ver Operação).'),
('PCT_FSE','Fornecimentos e serviços externos',0.18,PCT,'% do VN','Plano de abril: FSE = 18% do volume de negócios.'),
('PCT_FEE_INI','Fees de gestão (Potência) – primeiros anos',0.02,PCT,'% do VN','Fees reduzidos nos primeiros anos de exploração (decisão do promotor, 23/12/2026). Não há fees na pré-abertura.'),
('ANOS_FEE_INI','Número de anos com fees reduzidos',5,'0','anos','Primeiros 5 anos de exploração: 2027 a 2031 (2027 conta como ano 1, com 8 meses).'),
('PCT_FEE','Fees de gestão (Potência) – a partir do 6.º ano',0.055,PCT,'% do VN','5,5% do total das receitas a partir de 2032, incluindo a perpetuidade.'),
('PES_EXTRA','Reforço anual dos gastos com pessoal',200000,EUR,'€/ano','Decisão do promotor (23/12/2026). Valor fixo, sem atualização; proporcional a 8 meses em 2027.'),
]+([('PES_MAX','Limite dos gastos com pessoal a partir de 2028',0.33,PCT,'% do VN','Indicação do promotor: a partir do 2.º ano, os gastos com pessoal não ultrapassam 33% do total da receita. Em 2027 mantém-se o valor do plano.')] if JS else [])+[
('IRC','Taxa de IRC',0.20,PCT,'%','Como no plano de abril.'),
('sec','Investimento'),
('CAPEX','CAPEX da obra (apresentação)',16480000,EUR,'€','Mapa de controlo de investimento V04: 16 611 397 € previstos. A apresentação usa 16,48 M€ (abaixo do teto de 16,5 M€), por decisão do promotor.'),
('CAPEX_LIMITE','Teto de CAPEX usado no pedido ao banco',16500000,EUR,'€','Teto acordado para o cálculo do financiamento.'),
('FFE','Do qual FF&E (mobiliário e equipamento)',1184731.51,EUR2,'€','Mapa de controlo (rubrica FF&E).'),
('CAPEX_PAGO','CAPEX já pago até dezembro de 2026',9264287.19,EUR2,'€','Mapa de controlo (pagamentos s/IVA). Entra no investimento inicial da avaliação (momento 0).'),
('TERRENO','Terreno e prédios (entrada em espécie)',1563921,EUR,'€','Plano de abril. Entra no investimento inicial da avaliação; não é custo de obra.'),
('PRE_OPEX','Pré-abertura – gasto operacional',1334720.82,EUR2,'€','Orçamento de pré-abertura: pessoal, marketing, serviços, licenças e reserva de 5% (1 225 594,03 + 109 126,79). Gasto de 2027.'),
('PRE_CAPEX','Pré-abertura – equipamento (OS&E, IT, viaturas)',956941.67,EUR2,'€','Orçamento de pré-abertura. Ativo amortizado em 5 anos.'),
('TX_CONSTR','Taxa de amortização – construção, projeto e licenças',0.02,PCT,'%/ano','50 anos.'),
('TX_FFE','Taxa de amortização – FF&E',0.125,PCT,'%/ano','8 anos.'),
('TX_PRE','Taxa de amortização – equipamento de pré-abertura',0.20,PCT,'%/ano','5 anos.'),
('TX_MANUT','Taxa de amortização – CAPEX de manutenção',0.10,PCT,'%/ano','10 anos, a partir do ano seguinte ao investimento.'),
('MANUT_VALOR','CAPEX de manutenção',330000,EUR,'€','Renovação prevista no plano de abril.'),
('MANUT_ANO','Ano do CAPEX de manutenção',2037,'0','ano','Plano de abril.'),
('sec','Financiamento'),
('NB_ANT','Financiamento Novo Banco existente',2362573.5,EUR2,'€','Contratado (inclui TP).'),
('TX_NB_ANT','Taxa de juro – financiamento existente',0.024,PCT2,'%','Condições contratadas.'),
('PREST_NB_ANT','Prestação anual de capital – financiamento existente',214779,EUR,'€/ano','2029 a 2039; o remanescente é pago em 2040.'),
('NB_ANT_INICIO','Primeiro ano de reembolso – financiamento existente',2029,'0','ano','Como no plano de abril.'),
('NOVO_FIN','Nova tranche de investimento (Novo Banco)',None,EUR2,'€','Calculada na folha Investimento: necessidades – fontes asseguradas – linha de IVA.'),
('TX_NOVO','Taxa de juro – nova tranche e linha de IVA',0.04,PCT2,'%','Pressuposto a negociar.'),
('CARENCIA_FIM','Último ano de carência de capital',2028,'0','ano','Carência em 2027 e 2028 (só juros).'),
('N_AMORT','Número de amortizações anuais',15,'0','anos','Prestações de capital constantes de 2029 a 2043.'),
('LINHA_IVA','Linha de financiamento do IVA',400000,EUR,'€','Usada em 2027 e reembolsada em 2028 com os reembolsos de IVA da AT.'),
('ANO_REEMB_IVA','Ano de reembolso da linha de IVA',2028,'0','ano','Juros de meio ano nesse ano.'),
('CAIXA_INICIAL','Saldo de tesouraria em dezembro de 2026',None,EUR2,'€','Calculado na folha Investimento: fontes asseguradas – pagamentos já feitos (c/IVA). A confirmar com o extrato bancário.'),
('sec','Avaliação'),
('WACC','Custo médio ponderado do capital (WACC)',0.075,PCT,'%','Taxa constante em todos os anos (plano de abril: 8,0% a 8,7%).'),
('G','Crescimento na perpetuidade',0.025,PCT,'%','Aplicado ao FCFF de 2040 para o valor residual.'),
]
r=5; PR={}
for t in P:
    if t[0]=='sec': cell(ws,f'A{r}',t[1],f_sec); r+=1; continue
    n,lab,v,fmt,u,src=t; PR[n]=r
    cell(ws,f'A{r}',lab); cell(ws,f'C{r}',u,f_note); cell(ws,f'D{r}',src,f_note,wrap=True)
    if v is None: cell(ws,f'B{r}',None,f_link,fmt)
    else: cell(ws,f'B{r}',v,f_in,fmt,fill_in)
    name(n,f"Pressupostos!$B${r}"); r+=1
ws.freeze_panes='A5'

# ---------------- Dados_Abril
ws=sheet('Dados_Abril','Dados de base: plano de negócio de abril de 2026','Fonte: BP_VALEANDRO_20260427 (Luck Consultores). Valores em euros, s/IVA.',{'A':40,'B':12,**{c:11 for c in YC},L(NOTE):70})
header(ws,4,['Rubrica (plano de abril)','Unidade']+YEARS+['Nota'])
A={'rev':[2838365,3613366,3753252,3898594,4049607,4206512],'aloj':[2491916,3148526,3274467,3405446,3541663,3683330],
   'cmv':[281904,368053,380669,393726,407240,421228],'fse':[510906,650406,675585,701747,728929,757172],'pes':[1109216,1441167,1493852,1551197,1610836,1672860]}
A['rest']=[284840,391565,403312,415411,427873,440710]
lab={'rest':'Restaurante (hóspedes, 40% de captação a 50 €)','rev':'Volume de negócios total','aloj':'Do qual alojamento','cmv':'CMVMC','fse':'FSE (referência; o modelo usa 18% do VN)','pes':'Gastos com pessoal (73 colaboradores)'}
DA={}
for i,k in enumerate(['rev','aloj','cmv','fse','pes','rest']):
    r=5+i; DA[k]=r; cell(ws,f'A{r}',lab[k]); cell(ws,f'B{r}','€',f_note)
    for j,c in enumerate(YC):
        if j<6: cell(ws,f'{c}{r}',A[k][j],f_in,EUR,fill_in)
        else: cell(ws,f'{c}{r}',f'={YC[j-1]}{r}',fmt=EUR)
cell(ws,f'{L(NOTE)}5','2027 = 8 meses. 2028-2032 do plano de abril. 2033-2040: mantém-se o valor de 2032 (sem crescimento nominal após o ano cruzeiro).',f_note,wrap=True)
r=12; cell(ws,f'A{r}','Preços por noite (s/IVA)',f_sec)
header(ws,r+1,['Tipologia (n.º de quartos)','','Baixa abril','Média abril','Alta abril','Baixa atual','Média atual','Alta atual'])
pr=[('Duplo (39)',225,284,410),('Suite (4)',355,498,710)]
for i,(t,*v) in enumerate(pr):
    rr=r+2+i; cell(ws,f'A{rr}',t)
    for j,x in enumerate(v): cell(ws,f'{L(3+j)}{rr}',x,f_in,'#,##0 "€"',fill_in); cell(ws,f'{L(6+j)}{rr}',f'=ROUND(ROUND({L(3+j)}{rr}*FATOR_PRECO,2),0)',fmt='#,##0 "€"')
cell(ws,f'{L(NOTE)}{r+2}','Preço atual = preço de abril × FATOR_PRECO (Pressupostos). As receitas de alojamento do modelo usam o mesmo fator sobre o valor anual de abril.',f_note,wrap=True)
r=18; cell(ws,f'A{r}','Taxa de ocupação mensal a partir de 2028 (plano de abril)',f_sec)
mon=['Jan','Fev','Mar','Abr','Mai','Jun','Jul','Ago','Set','Out','Nov','Dez']; occ=[30,40,50,65,70,75,85,89,82,70,40,30]
header(ws,r+1,['','Média']+mon)
cell(ws,f'A{r+2}','Ocupação (%)'); cell(ws,f'B{r+2}',f'=AVERAGE(C{r+2}:N{r+2})/100',fmt='0%')
for j,x in enumerate(occ): cell(ws,f'{L(3+j)}{r+2}',x,f_in,'0',fill_in)
cell(ws,f'{L(NOTE)}{r+2}','Informativo (diapositivo 9). A ocupação não é alterada nesta versão; o efeito de ocupação já está nas receitas anuais de abril.',f_note,wrap=True)

# ---------------- Investimento
ws=sheet('Investimento','Investimento, fontes e pedido ao Novo Banco','Diapositivos 5 a 8. Valores s/IVA, salvo indicação.',{'A':55,'B':16,'C':11,'D':80})
IV={}
def irow(r,lab,v,font=f_norm,fmt=EUR,pctof=None,note='',bold=False,key=None,fill=None):
    cell(ws,f'A{r}',lab,f_bold if bold else f_norm,fill=fill)
    c=cell(ws,f'B{r}',v,font if not bold else Font(name=F,size=10,bold=True,color=font.color),fmt,fill if fill else (fill_in if font is f_in else None))
    if pctof: cell(ws,f'C{r}',f'=B{r}/{pctof}',fmt=PCT,fill=fill)
    if note: cell(ws,f'D{r}',note,f_note,wrap=True)
    if key: IV[key]=r
r=4; cell(ws,f'A{r}','1. Custo total do projeto',f_sec); header(ws,r+1,['Rubrica','Valor','% total','Nota'])
irow(6,'Construção – obra civil',14768419,f_in,pctof='$B$13',note='Mapa de controlo V04 (empreitada Oreco, TEC e adjudicações).')
irow(7,'FF&E – mobiliário e equipamento','=FFE',f_link,pctof='$B$13',note='Pressupostos.')
irow(8,'Projeto, arquitetura e especialidades',316052,f_in,pctof='$B$13',note='Mapa de controlo V04.')
irow(9,'Taxas e licenças',67042,f_in,pctof='$B$13',note='Mapa de controlo V04.')
irow(10,'Outros por adjudicar','=CAPEX-SUM(B6:B9)',pctof='$B$13',note='Valor de fecho: diferença até ao CAPEX da apresentação (16,48 M€).')
irow(11,'Subtotal obra (CAPEX)','=SUM(B6:B10)',pctof='$B$13',bold=True,fill=fill_tot,key='capex')
irow(12,'Pré-abertura','=B27',f_norm,pctof='$B$13',note='Secção 2.')
irow(13,'Custo total do projeto','=B11+B12',pctof='$B$13',bold=True,fill=fill_tot,key='total',note='Diapositivos 2 e 5 (18,77 M€).')
irow(14,'Terreno e prédios (entrada em espécie)','=TERRENO',f_link,note='Não faz parte do custo de obra; entra no investimento inicial da avaliação.')
irow(15,'Investimento total considerado (com terreno)','=B13+B14',bold=True,fill=fill_tot,key='invtot',note='Diapositivo 14 (20,3 M€).')
irow(16,'Controlo: subtotal CAPEX = pressuposto CAPEX','=B11-CAPEX',note='Deve ser 0.')
r=18; cell(ws,f'A{r}','2. Pré-abertura (até maio de 2027)',f_sec); header(ws,r+1,['Rubrica','Valor','% total','Nota'])
pre=[('OS&E e equipamento operacional',840742),('Pessoal (recrutamento, formação)',445290),('Operação, serviços e gerais',364000),('Marketing, marca e vendas',327411),('Sistemas e tecnologia',130093),('Reserva prudencial (5%)',109127),('Licenças, legal e seguros',75000)]
for i,(t,v) in enumerate(pre): irow(20+i,t,v,f_in,pctof='$B$27',note='Orçamento de pré-abertura.' if i==0 else '')
irow(27,'Total pré-abertura','=SUM(B20:B26)',pctof='$B$27',bold=True,fill=fill_tot,note='Diapositivo 6 (2,29 M€).')
irow(28,'Do qual equipamento (ativo, amortizado a 20%)','=PRE_CAPEX',f_link,note='Diapositivo 6 (957 k€).')
irow(29,'Do qual gasto operacional de 2027','=PRE_OPEX',f_link,note='Diapositivo 6 (1 335 k€). Entra no EBITDA de 2027.')
irow(30,'Diferença de arredondamento do orçamento','=B27-B28-B29',note='Arredondamento das rubricas ao euro.')
irow(31,'Teto da pré-abertura',2300000,f_in)
irow(32,'Margem até ao teto','=B31-B27',bold=True,note='Diapositivo 6 (8 k€).')
r=34; cell(ws,f'A{r}','3. Fontes de financiamento já asseguradas',f_sec); header(ws,r+1,['Fonte','Valor','% total','Estado'])
fo=[('Capitais próprios do acionista',2870000,'Realizado'),('Capitais próprios via financiamento CGD (Alísios)',4500000,'Realizado'),('Capitais próprios via Winds',683546.69,'Realizado'),('Financiamento Novo Banco + TP','=NB_ANT','Contratado'),('IVA já reembolsado pela AT',176586.94,'Recebido')]
for i,(t,v,e) in enumerate(fo): irow(36+i,t,v,f_link if isinstance(v,str) else f_in,EUR2,pctof='$B$41',note=e)
irow(41,'Total de fontes asseguradas','=SUM(B36:B40)',fmt=EUR2,pctof='$B$41',bold=True,fill=fill_tot,key='fontes',note='Diapositivo 7 (10,59 M€). Mapa de controlo, folha Mapa Financeiro.')
irow(42,'Capitais próprios no total das fontes','=SUM(B36:B38)',fmt=EUR2,pctof='$B$41',note='Diapositivo 7 (76%).')
irow(43,'Pagamentos já feitos até dezembro de 2026 (c/IVA)',9674693.57,f_in,EUR2,note='Mapa de controlo (pagamentos com IVA).')
irow(44,'Saldo teórico de tesouraria em dezembro de 2026','=B41-B43',fmt=EUR2,bold=True,fill=fill_tot,key='caixa',note='Ponto de partida da tesouraria (diapositivo 13). A confirmar com o extrato bancário.')
r=46; cell(ws,f'A{r}','4. Pedido ao Novo Banco',f_sec); header(ws,r+1,['Cálculo','Valor','','Nota'])
irow(48,'CAPEX da obra (teto)','=CAPEX_LIMITE',f_link,EUR2,note='Usa-se o teto de 16,5 M€ e não o CAPEX previsto, como margem.')
irow(49,'+ Pré-abertura','=PRE_OPEX+PRE_CAPEX',fmt=EUR2)
irow(50,'+ Financiamento do IVA da obra','=LINHA_IVA',f_link,EUR2)
irow(51,'– Fontes já asseguradas','=-B41',fmt=EUR2)
irow(52,'Novo financiamento pedido','=SUM(B48:B51)',fmt=EUR2,bold=True,fill=fill_tot,key='pedido',note='Diapositivos 2 e 8 (8,60 M€).')
irow(53,'  do qual linha de IVA','=LINHA_IVA',f_link,EUR2)
irow(54,'  do qual tranche de investimento','=B52-B53',fmt=EUR2,key='tranche',note='Liga a NOVO_FIN (Pressupostos): 4%, carência 2027-2028, 15 amortizações.')
irow(55,'+ Novo Banco já contratado','=NB_ANT',f_link,EUR2)
irow(56,'Exposição total ao Novo Banco','=B52+B55',fmt=EUR2,bold=True,fill=fill_tot,key='expo',note='Diapositivos 2 e 8 (10,96 M€).')
ws.freeze_panes='A4'
wb['Pressupostos'][f"B{PR['NOVO_FIN']}"]="=Investimento!B54"
wb['Pressupostos'][f"B{PR['CAIXA_INICIAL']}"]="=Investimento!B44"

# ---------- helper para folhas anuais
def ysheet(nm,title,sub):
    ws=sheet(nm,title,sub,{'A':46,'B':11,**{c:11 for c in YC},L(NOTE):75})
    header(ws,4,['Rubrica','Unidade']+YEARS+['Como se calcula'])
    for j,c in enumerate(YC): pass
    ws.freeze_panes='C5'; return ws
def yrow(ws,r,lab,fn,fmt=EUR,note='',unit='€',bold=False,font=None,fill=None):
    cell(ws,f'A{r}',lab,f_bold if bold else f_norm,fill=fill); cell(ws,f'B{r}',unit,f_note,fill=fill)
    for j,c in enumerate(YC):
        p=YC[j-1] if j else None
        cell(ws,f'{c}{r}',fn(c,p,j),Font(name=F,size=10,bold=bold,color=(font.color if font else None)),fmt,fill)
    if note: cell(ws,f'{L(NOTE)}{r}',note,f_note,wrap=True)
    for cc in range(1,NOTE): 
        if bold: ws.cell(row=r,column=cc).border=b_top
    return r
def ano(c): return f'{c}$4'
OP=q('Operação'); DA_=q('Dados_Abril'); AM=q('Amortizações'); DR_=q('DR'); DV=q('Dívida'); TS=q('Tesouraria'); AV=q('Avaliação')

# ---------------- Operação
ws=ysheet('Operação','Receitas, custos operacionais e EBITDA','Diapositivo 10 e base da DR. Valores em euros.')
cell(ws,'A5','Calendário',f_sec)
yrow(ws,6,'Fração do ano em operação',lambda c,p,j:f'=IF({ano(c)}=2027,MESES_2027/12,1)',FAC,'2027: 8/12 (abertura em maio). Restantes anos: 1.','fator')
cell(ws,'A8','Receitas',f_sec)
yrow(ws,9,'Volume de negócios – plano de abril',lambda c,p,j:f'={DA_}{c}{DA["rev"]}',note='Dados_Abril.',font=f_link)
yrow(ws,10,'Alojamento – plano de abril',lambda c,p,j:f'={DA_}{c}{DA["aloj"]}',note='Dados_Abril.',font=f_link)
yrow(ws,11,'Restauração, bar e eventos (complementares)',lambda c,p,j:f'={c}9-{c}10',note='VN de abril – alojamento de abril. Não é afetado pelo aumento de preços por noite.')
yrow(ws,12,'Alojamento com preços atualizados',lambda c,p,j:f'={c}10*FATOR_PRECO',note=f'Alojamento de abril × FATOR_PRECO ({PFS}): preços por noite +{PFP}%, mesma ocupação.')
yrow(ws,13,'Volume de negócios (caso base)',lambda c,p,j:f'={c}12+{c}11'+(f"+'Pacote'!{c}38" if JS else ''),note='Alojamento atualizado + complementares'+(' – receita do restaurante de abril que deixa de existir com o pacote (folha Pacote).' if JS else '.'))
yrow(ws,14,'Volume de negócios do cenário',lambda c,p,j:f'={c}13*FATOR_CENARIO',note='Igual ao caso base quando FATOR_CENARIO = 1. É este o VN da DR e da apresentação.',bold=True,fill=fill_tot)
yrow(ws,15,'Variação face ao plano de abril',lambda c,p,j:f'={c}14/{c}9-1',PCT,'','%')
cell(ws,'A17','Custos operacionais',f_sec)
yrow(ws,18,'CMVMC – plano de abril',lambda c,p,j:f'={DA_}{c}{DA["cmv"]}',note='Dados_Abril.',font=f_link)
yrow(ws,19,'  dos quais custo direto de F&B (abril)',lambda c,p,j:f'={c}18-PCT_CMV*{c}9',note='CMVMC de abril – 5% do VN de abril. É o custo das refeições e bebidas (40-45% das vendas de F&B); não depende do preço dos quartos.')
yrow(ws,20,'CMVMC',lambda c,p,j:f'=(PCT_CMV*{c}13+{c}19'+(f"+'Pacote'!{c}44" if JS else '')+')*FATOR_CENARIO',note='5% do VN atualizado (consumíveis) + custo direto de F&B'+(' + variação do custo direto com o pacote: jantares e restaurante de abril (folha Pacote).' if JS else '. Cresce com o VN do cenário.'))
yrow(ws,21,'FSE',lambda c,p,j:f'=PCT_FSE*{c}13*FATOR_CENARIO',note='18% do VN (energia, manutenção, comissões de venda, lavandaria, seguros, etc.).')
yrow(ws,22,'Gastos com pessoal – plano de abril',lambda c,p,j:f'={DA_}{c}{DA["pes"]}',note='73 colaboradores, +4% por ano até 2032.',font=f_link)
yrow(ws,23,'Reforço de pessoal',lambda c,p,j:f'=PES_EXTRA*{c}6',note='200 000 €/ano × fração do ano (133 333 € em 2027).')
yrow(ws,24,'Gastos com pessoal',(lambda c,p,j:f'={c}22+{c}23' if j==0 else f'=MIN({c}22+{c}23,PES_MAX*{c}14)') if JS else (lambda c,p,j:f'={c}22+{c}23'),note=('2027: plano de abril + reforço. A partir de 2028: o menor entre esse valor e 33% do volume de negócios.' if JS else 'Fixos: não variam com os cenários de receita.'))
yrow(ws,25,'Gastos de pré-abertura',lambda c,p,j:f'=IF({ano(c)}=2027,PRE_OPEX,0)',note='Gasto operacional da pré-abertura, todo em 2027.')
yrow(ws,26,'Fees de gestão (Potência)',lambda c,p,j:f'=IF({ano(c)}<2027+ANOS_FEE_INI,PCT_FEE_INI,PCT_FEE)*{c}14',note='2% do volume de negócios (total revenue) de 2027 a 2031; 5,5% a partir de 2032.')
yrow(ws,27,'Total de custos operacionais',lambda c,p,j:f'={c}20+{c}21+{c}24+{c}25+{c}26',bold=True)
cell(ws,'A28','Resultado operacional antes de amortizações',f_sec)
yrow(ws,29,'EBITDA',lambda c,p,j:f'={c}14-{c}27',note='VN do cenário – custos operacionais.',bold=True,fill=fill_tot)
yrow(ws,30,'Margem EBITDA',lambda c,p,j:f'=IF({c}14=0,0,{c}29/{c}14)',PCT,'EBITDA / VN.','%')
yrow(ws,31,'Pessoal em % do VN',lambda c,p,j:f'={c}24/{c}14',PCT,'Indicador de controlo.','%')


# ---------------- Pacote (só na versão JS)
if JS:
    ws=ysheet('Pacote','Pacote: pequeno-almoço e jantar incluídos no preço do quarto','Por pessoa e por noite. Ventilação do preço do quarto indicada pelo promotor. Valores s/IVA.')
    cell(ws,'A5','Pressupostos (editáveis)',f_sec)
    JP=[('QUARTOS','Número de quartos',43,'0','quartos','39 duplos + 4 suites.'),
        ('DENSIDADE','Densidade média por quarto',2,FAC,'pessoas','Indicação do promotor: 2 ou mais pessoas por quarto. Usado o mínimo (2,0).'),
        ('VENT_PA','Ventilação: pequeno-almoço por pessoa (2027)',15,EUR2,'€','Indicação do promotor. Sai do alojamento e passa para F&B.'),
        ('VENT_JANTAR','Ventilação: jantar por pessoa (2027)',35,EUR2,'€','Indicação do promotor. Sai do alojamento e passa para F&B.'),
        ('CRESC_COMPL','Atualização anual até 2032',0.03,PCT,'%/ano','Como os preços de F&B do plano de abril (+3%); constante após 2032.'),
        ('CUSTO_JANTAR','Custo direto do jantar',0.40,PCT,'% ventilação','Plano de abril: custo de restaurante de 40% das vendas.'),
        ('CUSTO_PA','Custo direto adicional do pequeno-almoço',0,PCT,'% ventilação','0%: o plano de abril já incluía o pequeno-almoço no preço do quarto, com custo nos consumíveis (5% do VN). A validar.'),
        ('CUSTO_REST_ABRIL','Custo direto do restaurante no plano de abril',0.40,PCT,'% receita','Só relevante se a receita do restaurante de abril sair.'),
        ('CAPT_JANTAR','Hóspedes que já jantavam no plano de abril',0.40,PCT,'%','Abril: 40% de captação, com custo já incluído. O custo adicional dos jantares incluídos aplica-se aos restantes 60%.'),
        ('RETIRA_REST','Retirar a receita do restaurante de abril (1 = sim, 0 = não)',0,'0','0/1','0: a receita total não muda (indicação do promotor). A ventilação só passa valor do alojamento para F&B.')]
    for k,(n,lab,v,fmt,u,src) in enumerate(JP):
        rr=6+k; cell(ws,f'A{rr}',lab); cell(ws,f'B{rr}',u,f_note); cell(ws,f'C{rr}',v,f_in,fmt,fill_in)
        cell(ws,f'{L(NOTE)}{rr}',src,f_note,wrap=True); name(n,f"'Pacote'!$C${rr}")
    cell(ws,'A16','Calendário mensal',f_sec)
    for k,mn in enumerate(['Jan','Fev','Mar','Abr','Mai','Jun','Jul','Ago','Set','Out','Nov','Dez']):
        c=L(3+k); cell(ws,f'{c}17',mn,f_bold,align='center')
        cell(ws,f'{c}18',[31,28,31,30,31,30,31,31,30,31,30,31][k],f_in,'0',fill_in)
        cell(ws,f'{c}19',f"='Dados_Abril'!{c}20",f_link,'0')
        cell(ws,f'{c}20',1 if k>=4 else 0,f_in,'0',fill_in)
    cell(ws,'A18','Dias do mês'); cell(ws,'A19','Ocupação (%)'); cell(ws,'A20','Em operação em 2027 (1 = sim)')
    cell(ws,f'{L(NOTE)}19','Perfil de ocupação do plano de abril (igual todos os anos). 2027 só de maio a dezembro.',f_note,wrap=True)
    cell(ws,'A22','Quartos e hóspedes',f_sec)
    yrow(ws,23,'Quartos-noite vendidos',lambda c,p,j:f'=IF({ano(c)}=2027,QUARTOS*SUMPRODUCT($C$18:$N$18,$C$19:$N$19,$C$20:$N$20)/100,QUARTOS*SUMPRODUCT($C$18:$N$18,$C$19:$N$19)/100)',note='Quartos × Σ (dias do mês × ocupação do mês).',unit='noites')
    yrow(ws,24,'Dias em operação',lambda c,p,j:f'=IF({ano(c)}=2027,SUMPRODUCT($C$18:$N$18,$C$20:$N$20),365)','0',unit='dias')
    yrow(ws,25,'Hóspedes-noite',lambda c,p,j:f'={c}23*DENSIDADE',note='Quartos-noite × densidade.',unit='pessoas')
    yrow(ws,26,'Índice de atualização',lambda c,p,j:f'=(1+CRESC_COMPL)^(MIN({ano(c)},2032)-2027)','0.0000',unit='fator')
    cell(ws,'A28','Ventilação do preço do quarto (não altera a receita total)',f_sec)
    yrow(ws,29,'Pequeno-almoço',lambda c,p,j:f'={c}25*VENT_PA*{c}26',note='Hóspedes-noite × 15 € (atualizado).')
    yrow(ws,30,'Jantar',lambda c,p,j:f'={c}25*VENT_JANTAR*{c}26',note='Hóspedes-noite × 35 € (atualizado).')
    yrow(ws,31,'Total ventilado para F&B',lambda c,p,j:f'={c}29+{c}30',bold=True)
    yrow(ws,32,'Alojamento antes da ventilação',lambda c,p,j:f"='Operação'!{c}12",font=f_link,note=f'Preço do quarto (+{PFP}% face a abril), que passa a incluir o pacote.')
    yrow(ws,33,'Alojamento líquido',lambda c,p,j:f'={c}32-{c}31',bold=True,note='Receita de quartos depois de retirar o pequeno-almoço e o jantar.')
    yrow(ws,34,'Ventilação em % do alojamento',lambda c,p,j:f'={c}31/{c}32',PCT,unit='%')
    cell(ws,'A36','Efeito na receita total',f_sec)
    yrow(ws,37,'Restaurante do plano de abril (hóspedes)',lambda c,p,j:f"='Dados_Abril'!{c}10",font=f_link,note='Abril: 40% dos hóspedes a jantar a 50 €. Mantém-se na receita (RETIRA_REST = 0).')
    yrow(ws,38,'Variação da receita total',lambda c,p,j:f'=-{c}37*RETIRA_REST',bold=True,fill=fill_tot,note='Entra no volume de negócios (Operação, linha 13).')
    cell(ws,'A40','Efeito nos custos diretos (CMVMC)',f_sec)
    yrow(ws,41,'Custo adicional dos jantares incluídos',lambda c,p,j:f'={c}30*(1-CAPT_JANTAR)*CUSTO_JANTAR',note='40% da ventilação do jantar, só para os 60% de hóspedes cujo jantar ainda não tinha custo no plano de abril.')
    yrow(ws,42,'Custo adicional do pequeno-almoço',lambda c,p,j:f'={c}29*CUSTO_PA',note='0% por defeito (já no plano de abril).')
    yrow(ws,43,'Custo do restaurante de abril que deixa de existir',lambda c,p,j:f'=-{c}37*CUSTO_REST_ABRIL*RETIRA_REST')
    yrow(ws,44,'Variação do custo direto',lambda c,p,j:f'={c}41+{c}42+{c}43',bold=True,fill=fill_tot,note='Entra no CMVMC (Operação, linha 20).')
    cell(ws,'A46','Repartição das receitas por departamento',f_sec)
    yrow(ws,47,'Alojamento (líquido)',lambda c,p,j:f'={c}33')
    yrow(ws,48,'F&B: pequeno-almoço e jantar ventilados',lambda c,p,j:f'={c}31')
    yrow(ws,49,'Restaurante, bar, minibar e eventos (plano de abril)',lambda c,p,j:f"='Operação'!{c}11+{c}38",note='Complementares de abril (sem alteração).')
    yrow(ws,50,'Volume de negócios',lambda c,p,j:f'=SUM({c}47:{c}49)',bold=True,note="Igual a Operação, linha 13.")
    yrow(ws,51,'Controlo: diferença para a Operação',lambda c,p,j:f"={c}50-'Operação'!{c}13",note='Deve ser 0.')

# ---------------- Amortizações
ws=ysheet('Amortizações','Amortizações','Diapositivo 11. Base: custo de aquisição s/IVA.')
yrow(ws,5,'Fração do ano',lambda c,p,j:f'={OP}{c}6',FAC,'Ativos entram em funcionamento em maio de 2027.','fator',font=f_link)
cell(ws,'A7','Construção, projeto e licenças',f_sec)
yrow(ws,8,'Base amortizável',lambda c,p,j:'=CAPEX-FFE',note='CAPEX – FF&E (16,48 M€ – 1,18 M€).')
yrow(ws,9,'Amortização do ano',lambda c,p,j:f'={c}8*TX_CONSTR*{c}5',note='2% ao ano (50 anos).')
cell(ws,'A11','FF&E – mobiliário e equipamento',f_sec)
yrow(ws,12,'Amortização acumulada no início do ano',lambda c,p,j:'=0' if j==0 else f'={p}14',note='')
yrow(ws,13,'Amortização do ano',lambda c,p,j:f'=MIN(FFE*TX_FFE*{c}5,FFE-{c}12)',note='12,5% ao ano até ficar totalmente amortizado (agosto de 2035). Limitado ao valor por amortizar.')
yrow(ws,14,'Amortização acumulada no fim do ano',lambda c,p,j:f'={c}12+{c}13')
cell(ws,'A16','Equipamento de pré-abertura (OS&E, IT, viaturas)',f_sec)
yrow(ws,17,'Amortização acumulada no início do ano',lambda c,p,j:'=0' if j==0 else f'={p}19')
yrow(ws,18,'Amortização do ano',lambda c,p,j:f'=MIN(PRE_CAPEX*TX_PRE*{c}5,PRE_CAPEX-{c}17)',note='20% ao ano (5 anos): de maio de 2027 a abril de 2032.')
yrow(ws,19,'Amortização acumulada no fim do ano',lambda c,p,j:f'={c}17+{c}18')
cell(ws,'A21','CAPEX de manutenção',f_sec)
yrow(ws,22,'Amortização do ano',lambda c,p,j:f'=IF({ano(c)}>MANUT_ANO,MANUT_VALOR*TX_MANUT,0)',note='330 k€ investidos em 2037, amortizados a 10% a partir de 2038.')
yrow(ws,24,'Total de amortizações',lambda c,p,j:f'={c}9+{c}13+{c}18+{c}22',bold=True,fill=fill_tot)

# ---------------- Dívida
ws=ysheet('Dívida','Financiamento, serviço da dívida e cobertura (DSCR)','Diapositivos 8 e 12. Juros calculados sobre o saldo no início de cada ano.')
cell(ws,'A5','Financiamento Novo Banco existente (2,36 M€; 2,4%)',f_sec)
yrow(ws,6,'Saldo no início do ano',lambda c,p,j:'=NB_ANT' if j==0 else f'={p}9')
yrow(ws,7,'Juros',lambda c,p,j:f'={c}6*TX_NB_ANT',note='Saldo inicial × 2,4%.')
yrow(ws,8,'Reembolso de capital',lambda c,p,j:f'=IF({ano(c)}<NB_ANT_INICIO,0,IF({ano(c)}=2040,{c}6,MIN(PREST_NB_ANT,{c}6)))',note='214 779 €/ano de 2029 a 2039; o remanescente em 2040.')
yrow(ws,9,'Saldo no fim do ano',lambda c,p,j:f'={c}6-{c}8')
cell(ws,'A11','Nova tranche de investimento (8,20 M€; 4,0%)',f_sec)
yrow(ws,12,'Saldo no início do ano',lambda c,p,j:'=NOVO_FIN' if j==0 else f'={p}15',note='Utilização total em 2027.')
yrow(ws,13,'Juros',lambda c,p,j:f'={c}12*TX_NOVO',note='Saldo inicial × 4,0%.')
yrow(ws,14,'Reembolso de capital',lambda c,p,j:f'=IF({ano(c)}>CARENCIA_FIM,MIN(NOVO_FIN/N_AMORT,{c}12),0)',note='Carência em 2027-2028; depois 1/15 do capital por ano (546 597 €), de 2029 a 2043.')
yrow(ws,15,'Saldo no fim do ano',lambda c,p,j:f'={c}12-{c}14',note='Em 2040 restam 3 prestações (2041-2043).')
cell(ws,'A17','Linha de financiamento do IVA (0,4 M€; 4,0%)',f_sec)
yrow(ws,18,'Saldo no início do ano',lambda c,p,j:'=LINHA_IVA' if j==0 else f'={p}21')
yrow(ws,19,'Juros',lambda c,p,j:f'={c}18*TX_NOVO*IF({ano(c)}=ANO_REEMB_IVA,0.5,1)',note='Ano completo em 2027; meio ano em 2028 (reembolso a meio do ano).')
yrow(ws,20,'Reembolso',lambda c,p,j:f'=IF({ano(c)}=ANO_REEMB_IVA,{c}18,0)',note='Pago com os reembolsos de IVA da AT. Não conta para o serviço da dívida (DSCR).')
yrow(ws,21,'Saldo no fim do ano',lambda c,p,j:f'={c}18-{c}20')
cell(ws,'A23','Totais',f_sec)
yrow(ws,24,'Juros totais',lambda c,p,j:f'={c}7+{c}13+{c}19',bold=True)
yrow(ws,25,'Reembolsos de capital (sem linha de IVA)',lambda c,p,j:f'={c}8+{c}14')
yrow(ws,26,'Serviço da dívida',lambda c,p,j:f'={c}24+{c}25',note='Juros + capital dos dois empréstimos de investimento.',bold=True,fill=fill_tot)
yrow(ws,27,'Dívida total no fim do ano',lambda c,p,j:f'={c}9+{c}15+{c}21',note='Diapositivo 12 (coluna Dívida).')
cell(ws,'A29','Cobertura do serviço da dívida',f_sec)
yrow(ws,30,'EBITDA',lambda c,p,j:f'={OP}{c}29',font=f_link)
yrow(ws,31,'– IRC pago',lambda c,p,j:f'=-{DR_}{c}14',font=f_link)
yrow(ws,32,'– CAPEX de manutenção',lambda c,p,j:f'=-IF({ano(c)}=MANUT_ANO,MANUT_VALOR,0)')
yrow(ws,33,'Meios disponíveis para o serviço da dívida',lambda c,p,j:f'=SUM({c}30:{c}32)',bold=True,note='Barras verdes do diapositivo 12.')
yrow(ws,34,'DSCR',lambda c,p,j:f'=IF({c}26=0,0,{c}33/{c}26)',X,'Meios disponíveis / serviço da dívida. 2027: ano de abertura com pré-abertura (sem significado). 2028: só juros.','x',bold=True,fill=fill_tot)
cell(ws,'A36','DSCR mínimo 2029-2040',f_bold); cell(ws,'C36',f'=MIN(E34:{YC[-1]}34)',f_bold,X)
cell(ws,'A37','DSCR mínimo 2029-2036',f_norm); cell(ws,'C37','=MIN(E34:L34)',f_norm,X)
cell(ws,'A38','DSCR máximo 2029-2036',f_norm); cell(ws,'C38','=MAX(E34:L34)',f_norm,X)
cell(ws,'A39','DSCR máximo 2029-2038 (texto do diapositivo 12)',f_norm); cell(ws,'C39','=MAX(E34:N34)',f_norm,X)
cell(ws,f'{L(NOTE)}36','Referência bancária habitual: DSCR mínimo entre 1,20x e 1,25x.',f_note,wrap=True)

# ---------------- DR
ws=ysheet('DR','Demonstração de resultados previsional','Diapositivo 11.')
yrow(ws,5,'Vendas e serviços prestados',lambda c,p,j:f'={OP}{c}14',font=f_link)
yrow(ws,6,'EBITDA',lambda c,p,j:f'={OP}{c}29',bold=True,font=f_link)
yrow(ws,7,'Amortizações',lambda c,p,j:f'=-{AM}{c}24',font=f_link)
yrow(ws,8,'EBIT (resultado operacional)',lambda c,p,j:f'={c}6+{c}7',bold=True)
yrow(ws,9,'Juros',lambda c,p,j:f'=-{DV}{c}24',font=f_link)
yrow(ws,10,'Resultado antes de impostos',lambda c,p,j:f'={c}8+{c}9',bold=True)
yrow(ws,11,'Prejuízos de anos anteriores por deduzir',lambda c,p,j:'=0' if j==0 else f'={p}13',note='Prejuízo acumulado no início do ano (valor negativo).')
yrow(ws,12,'Lucro tributável',lambda c,p,j:f'={c}10+{c}11',note='Resultado antes de impostos + prejuízos reportáveis.')
yrow(ws,13,'Prejuízo a reportar no fim do ano',lambda c,p,j:f'=MIN(0,{c}12)',note='Se o lucro tributável for negativo, passa para o ano seguinte. Simplificação: sem o limite de 65%.')
yrow(ws,14,'IRC',lambda c,p,j:f'=MAX(0,{c}12)*IRC',note='20% do lucro tributável positivo.')
yrow(ws,15,'Resultado líquido',lambda c,p,j:f'={c}10-{c}14',bold=True,fill=fill_tot)
yrow(ws,16,'Margem líquida',lambda c,p,j:f'={c}15/{c}5',PCT,'','%')

# ---------------- Tesouraria
ws=ysheet('Tesouraria','Tesouraria','Diapositivo 13. Fluxos de caixa anuais.')
yrow(ws,5,'Saldo no início do ano',lambda c,p,j:'=CAIXA_INICIAL' if j==0 else f'={p}16',note='2027: saldo teórico de dezembro de 2026 (Investimento).')
yrow(ws,6,'+ EBITDA',lambda c,p,j:f'={OP}{c}29',font=f_link)
yrow(ws,7,'– IRC',lambda c,p,j:f'=-{DR_}{c}14',font=f_link)
yrow(ws,8,'– Juros',lambda c,p,j:f'=-{DV}{c}24',font=f_link)
yrow(ws,9,'– Capital do financiamento existente',lambda c,p,j:f'=-{DV}{c}8',font=f_link)
yrow(ws,10,'– Capital da nova tranche',lambda c,p,j:f'=-{DV}{c}14',font=f_link)
yrow(ws,11,'– Reembolso da linha de IVA',lambda c,p,j:f'=-{DV}{c}20',font=f_link)
yrow(ws,12,'– CAPEX da obra por pagar',lambda c,p,j:f'=-IF({ano(c)}=2027,CAPEX-CAPEX_PAGO,0)',note='CAPEX – já pago até 2026 (7,22 M€), pago em 2027.')
yrow(ws,13,'– Equipamento de pré-abertura',lambda c,p,j:f'=-IF({ano(c)}=2027,PRE_CAPEX,0)')
yrow(ws,14,'– CAPEX de manutenção',lambda c,p,j:f'=-IF({ano(c)}=MANUT_ANO,MANUT_VALOR,0)')
yrow(ws,15,'+ Utilização do novo financiamento',lambda c,p,j:f'=IF({ano(c)}=2027,NOVO_FIN+LINHA_IVA,0)',note='Tranche de investimento + linha de IVA, em 2027.')
yrow(ws,16,'Saldo no fim do ano',lambda c,p,j:f'=SUM({c}5:{c}15)',bold=True,fill=fill_tot,note='Sem distribuição de dividendos. O reembolso das prestações suplementares à Alísios II fica subordinado ao serviço da dívida.')
yrow(ws,17,'Variação anual',lambda c,p,j:f'={c}16-{c}5')

# ---------------- Avaliação
ws=ysheet('Avaliação','Avaliação do projeto: FCFF, VAL, TIR e perpetuidade','Diapositivo 14. Metodologia do plano de abril (fluxos de caixa livres para a empresa).')
cell(ws,'A5','Fluxo de caixa livre (FCFF)',f_sec)
yrow(ws,6,'EBIT',lambda c,p,j:f'={DR_}{c}8',font=f_link)
yrow(ws,7,'– Imposto sobre o EBIT',lambda c,p,j:f'=-MAX(0,{c}6)*IRC',note='IRC teórico sobre o EBIT (sem reporte de prejuízos nem efeito dos juros, que estão no WACC).')
yrow(ws,8,'NOPAT (EBIT após imposto)',lambda c,p,j:f'={c}6+{c}7')
yrow(ws,9,'+ Amortizações',lambda c,p,j:f'={AM}{c}24',font=f_link)
yrow(ws,10,'– Investimento (CAPEX)',lambda c,p,j:f'={TS}{c}12+{TS}{c}13+{TS}{c}14',note='CAPEX por pagar e pré-abertura em 2027; manutenção em 2037.',font=f_link)
yrow(ws,11,'FCFF',lambda c,p,j:f'={c}8+{c}9+{c}10',bold=True,fill=fill_tot)
cell(ws,'A13','Desconto',f_sec)
yrow(ws,14,'Período (t)',lambda c,p,j:f'={j+1}','0','2027 = ano 1; o investimento já feito está no momento 0 (fim de 2026).','ano')
yrow(ws,15,'WACC do ano',lambda c,p,j:'=WACC',PCT,'7,5% constante.','%')
yrow(ws,16,'Fator de desconto',lambda c,p,j:(f'=1/(1+{c}15)' if j==0 else f'={p}16/(1+{c}15)'),'0.0000','1 / (1 + WACC)^t, acumulado ano a ano.','fator')
yrow(ws,17,'FCFF atualizado',lambda c,p,j:f'={c}11*{c}16')
LC=YC[-1]
cell(ws,'A19','Perpetuidade (valor residual em 2040)',f_sec)
items=[(20,'FCFF de 2040',f'={LC}11',EUR,'Último ano projetado.'),
(21,'Crescimento na perpetuidade (g)','=G',PCT,'Pressupostos.'),
(22,'WACC','=WACC',PCT,'Pressupostos.'),
(23,'FCFF de 2041','=B20*(1+B21)',EUR,'FCFF 2040 × (1 + g).'),
(24,'Valor da perpetuidade em 2040','=B23/(B22-B21)',EUR,'Modelo de Gordon: FCFF 2041 / (WACC – g).'),
(25,'Fator de desconto de 2040',f'={LC}16','0.0000','1 / 1,075^14.'),
(26,'Valor atual da perpetuidade','=B24*B25',EUR,''),
]
for rr,lab,fm,fmt,nt in items: cell(ws,f'A{rr}',lab,f_bold if rr in (24,26) else f_norm); cell(ws,f'B{rr}',fm,f_bold if rr in (24,26) else f_norm,fmt); cell(ws,f'C{rr}',nt,f_note)
cell(ws,'A28','Valor atual líquido (VAL)',f_sec)
items=[(29,'Investimento inicial (momento 0)','=-(TERRENO+CAPEX_PAGO)','Terreno (1,56 M€) + CAPEX já pago até 2026 (9,26 M€).'),
(30,'Soma dos FCFF 2027-2040 atualizados',f'=SUM(C17:{LC}17)','Inclui o CAPEX por pagar de 2027 (FCFF de 2027 negativo).'),
(31,'Valor atual da perpetuidade','=B26',''),
(32,'VAL','=SUM(B29:B31)','Diapositivos 2 e 14.'),
(33,'Peso da perpetuidade no valor do projeto','=B31/(B30+B31)','Parte do valor criado que depende do valor residual.')]
for rr,lab,fm,nt in items: cell(ws,f'A{rr}',lab,f_bold if rr==32 else f_norm,fill=fill_tot if rr==32 else None); cell(ws,f'B{rr}',fm,f_bold if rr==32 else f_norm,PCT if rr==33 else EUR,fill_tot if rr==32 else None); cell(ws,f'C{rr}',nt,f_note)
cell(ws,'A35','Taxa interna de rendibilidade (TIR)',f_sec)
cell(ws,'A36','Fluxos para a TIR (momento 0 na coluna B)',f_norm); cell(ws,'B36','=B29',f_norm,EUR)
for j,c in enumerate(YC): cell(ws,f'{c}36',f'={c}11' + (f'+B24' if j==len(YC)-1 else ''),f_norm,EUR)
cell(ws,f'{L(NOTE)}36','FCFF de cada ano; em 2040 soma-se o valor da perpetuidade.',f_note,wrap=True)
cell(ws,'A37','TIR do projeto',f_bold,fill=fill_tot); cell(ws,'B37',f'=IRR(B36:{LC}36)',f_bold,PCT2,fill_tot)
cell(ws,'C37','Diapositivo 14. Comparar com o WACC (7,5%). Inclui o valor residual, que depende do WACC.',f_note)
cell(ws,'A38','Diferença TIR – WACC',f_norm); cell(ws,'B38','=B37-WACC',f_norm,PCT2)
ws.column_dimensions['B'].width=14

# ---------------- Sensibilidade
ws=sheet('Sensibilidade','Análises de sensibilidade','Diapositivo 14 (cenários de receitas) e análise complementar.',{'A':38,'B':14,'C':12,'D':14,'E':14,'F':14,'G':14,'H':14,'I':60})
cell(ws,'A4','1. Cenários de receitas (todas as receitas; custos variáveis acompanham, pessoal fixo)',f_sec)
header(ws,5,['Cenário','Fator','VAL','TIR','DSCR mínimo','EBITDA 2032'])
for i,(k,lab) in enumerate([('0.9','-10% receitas'),('1.0','Base'+(' (com pacote)' if JS else '')),('1.1','+10% receitas'),('1.2','+20% receitas')]):
    s=M['sens'][k]; r=6+i
    cell(ws,f'A{r}',lab,f_bold if k=='1.0' else f_norm); cell(ws,f'B{r}',float(k),f_in,FAC,fill_in)
    cell(ws,f'C{r}',s['val'],f_in,EUR,fill_in); cell(ws,f'D{r}',round(s['tir'],6),f_in,PCT,fill_in); cell(ws,f'E{r}',round(s['dscr_min'],4),f_in,X,fill_in); cell(ws,f'F{r}',round(s['ebitda32'],2),f_in,EUR,fill_in)
cell(ws,'I6','Valores obtidos correndo o modelo completo com FATOR_CENARIO igual ao fator da coluna B. Para confirmar: altere FATOR_CENARIO em Pressupostos e veja Avaliação!B32, B37, Dívida!C36 e Operação!H29.',f_note,wrap=True)
cell(ws,'A11','Controlo: VAL do caso base = Avaliação',f_norm); cell(ws,'C11',f"=C7-{AV}B32",f_norm,EUR); cell(ws,'I11','Deve ser 0 com FATOR_CENARIO = 1.',f_note)
cell(ws,'A12','Variação de receitas para VAL = 0',f_bold); cell(ws,'C12',round(M['be']-1,6),f_in,PCT,fill_in)
cell(ws,'I12','Negativo: quebra que anula o VAL; positivo: aumento necessário para o VAL ficar positivo. Fator de receitas com VAL = 0, obtido por iteração (bisseção) sobre o modelo completo. Diapositivos 2 e 14.',f_note,wrap=True)
cell(ws,'A15','2. Preços por noite face a abril (com pessoal +200 k€/ano e fees de 2% até 2031 e 5,5% depois)',f_sec)
header(ws,16,['Preços face a abril','Fator','VAL','TIR','DSCR mínimo','EBITDA 2032','Caixa 2040','Receitas p/ VAL=0'])
for i,(p,v) in enumerate(SC['price']):
    r=17+i; cell(ws,f'A{r}',f'+{round((p-1)*100)}%'+(' (atual)' if abs(p-PF)<1e-9 else ''),f_bold if abs(p-PF)<1e-9 else f_norm)
    cell(ws,f'B{r}',p,f_in,FAC,fill_in); cell(ws,f'C{r}',v['val'],f_in,EUR,fill_in); cell(ws,f'D{r}',round(v['tir'],6),f_in,PCT,fill_in)
    cell(ws,f'E{r}',round(v['dmin'],4),f_in,X,fill_in); cell(ws,f'F{r}',round(v['eb32'],2),f_in,EUR,fill_in); cell(ws,f'G{r}',round(v['c40'],2),f_in,EUR,fill_in)
    cell(ws,f'H{r}',round(v['be']-1,6),f_in,'+0%;-0%;0%',fill_in)
cell(ws,'I17','Modelo completo corrido com FATOR_PRECO igual à coluna B. Para confirmar, altere FATOR_PRECO em Pressupostos.',f_note,wrap=True)
cell(ws,'A24','3. VAL em função do WACC e do crescimento na perpetuidade (fórmulas)',f_sec)
cell(ws,'A25','Linhas: WACC. Colunas: crescimento g. Usa os FCFF da folha Avaliação.',f_note)
gs=[0.015,0.02,0.025,0.03]; ws_=[0.065,0.07,0.075,0.08,0.085]
cell(ws,'A26','WACC \\ g',f_head,fill=fill_head)
for j,g in enumerate(gs): cell(ws,f'{L(2+j)}26',g,Font(name=F,size=10,bold=True,color='0000FF'),PCT,fill_in)
FC=f"{AV}$C$11:${LC}$11"; TT=f"{AV}$C$14:${LC}$14"; F40=f"{AV}${LC}$11"; I0=f"{AV}$B$29"
for i,w in enumerate(ws_):
    r=27+i; cell(ws,f'A{r}',w,Font(name=F,size=10,bold=True,color='0000FF'),PCT,fill_in)
    for j in range(len(gs)):
        gc=f'{L(2+j)}$26'; wc=f'$A{r}'
        cell(ws,f'{L(2+j)}{r}',f'={I0}+SUMPRODUCT({FC}/(1+{wc})^{TT})+{F40}*(1+{gc})/({wc}-{gc})/(1+{wc})^14',f_norm,EUR)
cell(ws,'I27','VAL = investimento inicial + Σ FCFF_t/(1+WACC)^t + FCFF_2040 × (1+g)/(WACC – g)/(1+WACC)^14. A célula WACC 7,5% / g 2,5% é igual ao VAL da folha Avaliação.',f_note,wrap=True)
cell(ws,'A33','Controlo: grelha (7,5%; 2,5%) = Avaliação',f_norm); cell(ws,'B33',f'=D29-{AV}B32',f_norm,EUR)

# ---------------- Comparativo
ws=sheet('Comparativo','Comparativo entre versões do plano','Cada linha acrescenta uma alteração à anterior. Valores recalculados com o modelo corrigido (amortização do FF&E).',{'A':40,'B':12,'C':9,'D':9,'E':9,'F':11,'G':14,'H':9,'I':12,'J':14,'K':12,'L':12,'M':14,'N':11})
header(ws,4,['Versão','CAPEX','WACC','g','Preços','Pessoal +','VAL','TIR','DSCR mín.','EBITDA 2032','Caixa 2027','Caixa 2040','Efeito no VAL','Fees'])
cell(ws,'A5','Plano de abril (Luck Consultores)',f_norm); cell(ws,'B5',11245000,f_in,EUR,fill_in); cell(ws,'C5','8,0-8,7%',f_in,fill=fill_in); cell(ws,'D5','≈1,5%',f_in,fill=fill_in)
cell(ws,'E5',1,f_in,FAC,fill_in); cell(ws,'F5',0,f_in,EUR,fill_in); cell(ws,'G5',1160000,f_in,EUR,fill_in); cell(ws,'H5',0.0896,f_in,PCT2,fill_in); cell(ws,'J5',1355252,f_in,EUR,fill_in); cell(ws,'L5',4480000,f_in,EUR,fill_in)
cell(ws,'N5',0,f_in,PCT,fill_in); cell(ws,'O5','Do documento de abril: investimento de 12,81 M€ com terreno; sem pré-abertura e com dívida de 2,36 M€. Não comparável diretamente.',f_note)
for i,(n,capex,w,g,(p,),*rest) in enumerate([(h[0],h[1],h[2],h[3],(h[4],)) for h in []]): pass
VER=[('1.ª versão (22/12)',16609281.89,'8,1-8,7%',0.015,1.0,0),('CAPEX 16,48 M€',16480000,'8,1-8,7%',0.015,1.0,0),('WACC 7,5%',16480000,0.075,0.015,1.0,0),('Perpetuidade 2,5%',16480000,0.075,0.025,1.0,0),
     ('Preços +25%',16480000,0.075,0.025,1.25,0),('Preços +18,75% (+25% e –5%)',16480000,0.075,0.025,1.1875,0),('Preços +20%',16480000,0.075,0.025,1.2,0),('Pessoal +200 k€/ano',16480000,0.075,0.025,1.2,200000),('Preços +15%',16480000,0.075,0.025,1.15,200000),('Fees de gestão 5,5%',16480000,0.075,0.025,1.15,200000),('Preços +25% com fees',16480000,0.075,0.025,1.25,200000),('Preços +15%, fees 2% até 2031'+('' if JS else ' (versão atual)'),16480000,0.075,0.025,1.15,200000)]+([('Pacote PA + jantar, pessoal ≤ 33%, preços +18% (esta versão)',16480000,0.075,0.025,PF,200000)] if JS else [])
for i,((n,cx,w,g,p,pe),h) in enumerate(zip(VER,SC['hist'])):
    v=h[-1]; r=6+i; b=(i==len(VER)-1)
    cell(ws,f'N{r}','2% → 5,5%' if i>=len(VER)-1-JS else (0.055 if i>=len(VER)-3-JS else 0),f_in,PCT,fill_in)
    cell(ws,f'A{r}',n,f_bold if b else f_norm,fill=fill_tot if b else None)
    for col,val,fmt in [('B',cx,EUR),('C',w,PCT),('D',g,PCT),('E',p,'0.00'),('F',pe,EUR),('G',v['val'],EUR),('H',round(v['tir'],6),PCT2),('I',round(v['dmin'],4),X),('J',round(v['eb32'],2),EUR),('K',round(v['c27'],2),EUR),('L',round(v['c40'],2),EUR)]:
        cell(ws,f'{col}{r}',val,f_in,fmt if not isinstance(val,str) else None,fill_in)
    cell(ws,f'M{r}','' if i==0 else f'=G{r}-G{r-1}',f_bold if b else f_norm,EUR,fill_tot if b else None)
r=6+len(VER)
cell(ws,f'A{r+1}','Controlo: versão atual = Avaliação',f_norm); cell(ws,f'G{r+1}',f'=G{r-1}-{AV}B32',f_norm,EUR)
cell(ws,f'A{r+3}','Leitura',f_sec)
for k,t in enumerate(['A WACC e a perpetuidade só mudam a avaliação; não alteram a capacidade de pagar a dívida (DSCR igual).','Os preços por noite são a única alteração que mexe na operação: melhoram o EBITDA, o DSCR e a tesouraria.','O reforço de 200 k€/ano em pessoal retira cerca de 2,5 M€ ao VAL e 0,17x ao DSCR mínimo; os fees de gestão de 5,5% retiram cerca de 3,2 M€ ao VAL e 0,23x ao DSCR mínimo.','Valores de cada linha obtidos correndo o modelo completo com os pressupostos indicados (colunas B a F).']):
    cell(ws,f'A{r+4+k}',t,f_note)

# ---------------- Diapositivos
ws=sheet('Diapositivos','Ligação dos números da apresentação às células de cálculo','Valores calculados neste ficheiro; devem coincidir com a apresentação.',{'A':8,'B':38,'C':48,'D':16,'E':40})
header(ws,4,['Diap.','Título','Número','Valor','Origem'])
D=[(2,'Sumário executivo','Custo total do projeto','=Investimento!B13',EUR,'Investimento!B13'),
(2,'Sumário executivo','Fontes já realizadas ou contratadas','=Investimento!B41',EUR,'Investimento!B41'),
(2,'Sumário executivo','Novo financiamento pedido ao Novo Banco','=Investimento!B52',EUR,'Investimento!B52'),
(2,'Sumário executivo','Exposição total ao Novo Banco','=Investimento!B56',EUR,'Investimento!B56'),
(2,'Sumário executivo','% do custo já pago','=CAPEX_PAGO/Investimento!B13',PCT,'CAPEX pago / custo total'),
(2,'Sumário executivo','Volume de negócios 2032',f'={OP}H14',EUR,'Operação!H14'),
(2,'Sumário executivo','EBITDA 2032',f'={OP}H29',EUR,'Operação!H29'),
(2,'Sumário executivo','Margem EBITDA 2032',f'={OP}H30',PCT,'Operação!H30'),
(2,'Sumário executivo','DSCR mínimo 2029-2036',f'={DV}C37',X,'Dívida!C37'),
(2,'Sumário executivo','DSCR máximo 2029-2036',f'={DV}C38',X,'Dívida!C38'),
(2,'Sumário executivo','VAL',f'={AV}B32',EUR,'Avaliação!B32'),
(2,'Sumário executivo','Variação de receitas para VAL = 0','=Sensibilidade!C12',PCT,'Sensibilidade!C12'),
(5,'Custo total do projeto','CAPEX da obra','=Investimento!B11',EUR,'Investimento!B11'),
(5,'Custo total do projeto','Pré-abertura','=Investimento!B12',EUR,'Investimento!B12'),
(6,'Pré-abertura','Equipamento (ativo)','=Investimento!B28',EUR,'Investimento!B28'),
(6,'Pré-abertura','Gasto operacional de 2027','=Investimento!B29',EUR,'Investimento!B29'),
(6,'Pré-abertura','Margem até ao teto','=Investimento!B32',EUR,'Investimento!B32'),
(7,'Fontes asseguradas','Peso dos capitais próprios','=Investimento!C42',PCT,'Investimento!C42'),
(8,'Pedido ao Novo Banco','Tranche de investimento','=NOVO_FIN',EUR,'Investimento!B54'),
(9,'Pressupostos operacionais','Preço duplo, época alta',f"={DA_}H14",'#,##0 "€"','Dados_Abril!H14'),
(9,'Pressupostos operacionais','Preço suite, época alta',f"={DA_}H15",'#,##0 "€"','Dados_Abril!H15'),
(10,'Receitas e EBITDA','EBITDA 2027',f'={OP}C29',EUR,'Operação!C29'),
(10,'Receitas e EBITDA','EBITDA 2028',f'={OP}D29',EUR,'Operação!D29'),
(10,'Receitas e EBITDA','Fees de gestão 2032',f'={OP}H26',EUR,'Operação!H26'),
(11,'Demonstração de resultados','Resultado líquido 2027',f'={DR_}C15',EUR,'DR!C15'),
(11,'Demonstração de resultados','Resultado líquido 2032',f'={DR_}H15',EUR,'DR!H15'),
(12,'Serviço da dívida','DSCR 2029',f'={DV}E34',X,'Dívida!E34'),
(12,'Serviço da dívida','DSCR 2037 (CAPEX de manutenção)',f'={DV}M34',X,'Dívida!M34'),
(12,'Serviço da dívida','DSCR máximo 2029-2038',f'={DV}C39',X,'Dívida!C39'),
(13,'Tesouraria','Caixa no fim de 2027',f'={TS}C16',EUR,'Tesouraria!C16'),
(13,'Tesouraria','Caixa no fim de 2040',f'={TS}P16',EUR,'Tesouraria!P16'),
(14,'Viabilidade','VAL',f'={AV}B32',EUR,'Avaliação!B32'),
(14,'Viabilidade','TIR',f'={AV}B37',PCT,'Avaliação!B37'),
(14,'Viabilidade','Investimento total (com terreno)','=Investimento!B15',EUR,'Investimento!B15'),
(14,'Viabilidade','Valor da perpetuidade em 2040',f'={AV}B24',EUR,'Avaliação!B24'),
(14,'Viabilidade','Valor atual da perpetuidade',f'={AV}B26',EUR,'Avaliação!B26'),
]
for i,(n,t,lab,fm,fmt,src) in enumerate(D):
    r=5+i; cell(ws,f'A{r}',n,align='center'); cell(ws,f'B{r}',t); cell(ws,f'C{r}',lab); cell(ws,f'D{r}',fm,f_link,fmt); cell(ws,f'E{r}',src,f_note)

wb.move_sheet('Diapositivos',offset=-(len(wb.sheetnames)-2))
if JS:
    if not MAIN: del wb['Diapositivos']
    sh=wb['Pacote']; wb._sheets.remove(sh); wb._sheets.insert(wb.sheetnames.index('Operação')+1,sh)
for w in wb.worksheets:
    w.sheet_properties.tabColor = TERRA if w.title in ('Pressupostos',) else OLIVE
    w.page_setup.orientation='landscape'; w.page_setup.fitToWidth=1; w.sheet_properties.pageSetUpPr.fitToPage=True; w.page_setup.fitToHeight=0
wb.save(OUT); print('saved',wb.sheetnames)
