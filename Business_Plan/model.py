import json
Y=list(range(2027,2041))
rev=[2838365,3613366,3753252,3898594,4049607,4206512]+[4206512]*8
rev_aloj=[2491916,3148526,3274467,3405446,3541663,3683330]+[3683330]*8
cmv=[281904,368053,380669,393726,407240,421228]+[421228]*8
fse=[510906,650406,675585,701747,728929,757172]+[757172]*8
pes=[1109216,1441167,1493852,1551197,1610836,1672860]+[1672860]*8
CAPEX=16480000.00; PAGO=9264287.19; LAND=1563921
PRE_OPEX=1225594.03+109126.79; PRE_CAPEX=956941.67
DEP_BLD=CAPEX-1184731.51; FFE=1184731.51
NB_OLD=2362573.5; R_OLD=0.024
NEW_INV=8598955.36-400000; IVA=400000; R_NEW=0.04; GRACE_END=2028; N_AMORT=15
import os
PRICE=1.18 if int(os.environ.get('JS','0')) else 1.15  # pacote: +18% face a abril
REV0=rev[:]; FB_DIR=[c-0.05*r for c,r in zip(cmv,REV0)]
rev=[r+a*(PRICE-1) for r,a in zip(REV0,rev_aloj)]
rev_aloj=[a*PRICE for a in rev_aloj]
cmv=[0.05*r+f for r,f in zip(rev,FB_DIR)]
fse=[0.18*r for r in rev]
PES_EXTRA=200000
pes=[p+PES_EXTRA*(8/12 if i==0 else 1) for i,p in enumerate(pes)]
import os
JS=int(os.environ.get('JS','0'))  # 1 = pacote: pequeno-almoço e jantar incluídos no preço do quarto (spa fica no alojamento, sem custo)
QUARTOS=43; DENS=2.0; V_PA=15.0; V_JANTAR=35.0; G_COMPL=0.03; C_JANTAR=0.40; C_PA=0.0; C_SPA=0.0; C_REST=0.40; CAPT=0.40; RETIRA_REST=0  # receita total não muda: o restaurante de abril mantém-se
DIAS=[31,28,31,30,31,30,31,31,30,31,30,31]; OCC=[30,40,50,65,70,75,85,89,82,70,40,30]
REST_ABRIL=[284840,391565,403312,415411,427873,440710]+[440710]*8  # receita do restaurante no plano de abril (hóspedes, 40% captação)
RN=[QUARTOS*sum(d*o/100 for m,(d,o) in enumerate(zip(DIAS,OCC)) if (y>2027 or m>=4)) for y in Y]
PAX=[n*DENS for n in RN]; IDX=[(1+G_COMPL)**(min(y,2032)-2027) for y in Y]
VENT_PA=[JS*p*V_PA*k for p,k in zip(PAX,IDX)]; VENT_J=[JS*p*V_JANTAR*k for p,k in zip(PAX,IDX)]
REST_OUT=[JS*RETIRA_REST*x for x in REST_ABRIL]
SPA_COST=[JS*p*C_SPA*k for p,k in zip(PAX,IDX)]
JS_REV=[-x for x in REST_OUT]  # a ventilação não altera a receita total; sai a receita de restaurante de abril
JS_COST=[vj*(1-CAPT)*C_JANTAR+vp*C_PA+sc-ro*C_REST for vj,vp,sc,ro in zip(VENT_J,VENT_PA,SPA_COST,REST_OUT)]
rev=[r+x for r,x in zip(rev,JS_REV)]
cmv=[c+0.05*x+k for c,x,k in zip(cmv,JS_REV,JS_COST)]
fse=[0.18*r for r in rev]
PES_MAX=0.33 if JS else None  # versão pacote: pessoal limitado a 33% da receita a partir de 2028
FEE=0.055  # fees de gestão Potência, % do total revenue em exploração (a partir do 6.º ano)
FEE_INI=0.02; FEE_ANOS=5  # fees reduzidos nos primeiros 5 anos de exploração (2027-2031)
FEE_Y=[FEE_INI if y<2027+FEE_ANOS else FEE for y in Y]
T=0.20; MAINT={2037:330000}
WACC=[0.075]*14; G=0.025
def run(revf=1.0, r_new=R_NEW, n_amort=N_AMORT):
    out={'pes':[]}; out.update({k:[] for k in 'rev ebitda dep ebit juros ebt imp rl serv_div dscr divida caixa fcff'.split()})
    debt_old=NB_OLD; debt_new=NEW_INV; iva=IVA; loss=0; cash=918013.56; ffe_acc=0
    amort_new=NEW_INV/n_amort
    for i,y in enumerate(Y):
        r=rev[i]*revf; var=(cmv[i]+fse[i])*revf  # custos variaveis indexados ao VN
        pes_i=pes[i] if (PES_MAX is None or y==2027) else min(pes[i],PES_MAX*r)
        out['pes'].append(pes_i)
        ebitda=r-var-pes_i-FEE_Y[i]*r-(PRE_OPEX if y==2027 else 0)
        f=8/12 if y==2027 else 1
        ffe_dep=min(FFE*0.125*f, FFE-ffe_acc); ffe_acc+=ffe_dep
        dep=DEP_BLD*0.02*f + ffe_dep + (PRE_CAPEX*0.2*f if y<=2031 else (PRE_CAPEX*0.2*(4/12) if y==2032 else 0)) + sum(v*0.1 for k,v in MAINT.items() if y>k)
        ebit=ebitda-dep
        j=debt_old*R_OLD+debt_new*r_new+iva*r_new*(1 if y==2027 else 0.5 if y==2028 else 0)
        ebt=ebit-j
        base=ebt+loss
        if base<0: loss=base; tax=0
        else: loss=0; tax=base*T
        rl=ebt-tax
        p_old=214779 if 2029<=y<=2039 else (NB_OLD-214779*11 if y==2040 else 0)
        p_new=amort_new if y>GRACE_END else 0
        p_iva=IVA if y==2028 else 0
        serv=j+p_old+p_new
        dscr=(ebitda-tax-MAINT.get(y,0))/serv if serv else None
        capex=(CAPEX-PAGO+PRE_CAPEX if y==2027 else 0)+MAINT.get(y,0)
        inflow=(NEW_INV+IVA if y==2027 else 0)
        cash+= ebitda-tax-j-p_old-p_new-p_iva-capex+inflow-(CAPEX-16500000 if y==2027 else 0)*0
        debt_old-=p_old; debt_new-=p_new; iva-=p_iva
        fcff=ebit*(1-T) if ebit>0 else ebit
        fcff=fcff+dep-capex
        for k,v in zip([k for k in out if k!='pes'],[r,ebitda,dep,ebit,j,ebt,tax,rl,serv,dscr,debt_old+debt_new+iva,cash,fcff]): out[k].append(v)
    # VAL: investimento ate 2026 (terreno + capex pago) em t0
    inv0=LAND+PAGO
    flows=[-inv0]+out['fcff'][:]
    tv=out['fcff'][-1]*(1+G)/(WACC[-1]-G)
    pv=-inv0; disc=1
    for i,cf in enumerate(out['fcff']):
        disc*= (1+WACC[i]); cfx=cf+(tv if i==len(Y)-1 else 0); pv+=cfx/disc
    fl=[-inv0]+[cf+(tv if i==len(Y)-1 else 0) for i,cf in enumerate(out['fcff'])]
    lo,hi=-0.5,0.5
    for _ in range(200):
        mid=(lo+hi)/2; npv=sum(c/(1+mid)**k for k,c in enumerate(fl))
        lo,hi=(mid,hi) if npv>0 else (lo,mid)
    out['val']=pv; out['tir']=mid; out['tv']=tv; out['inv0']=inv0
    return out
base=run()
sens={}
for f in (0.9,1.0,1.1,1.2): o=run(f); sens[str(f)]=dict(val=o['val'],tir=o['tir'],dscr_min=min(d for d in o['dscr'][2:] if d), ebitda32=o['ebitda'][5])
# revf para VAL=0
lo,hi=0.5,2.0
for _ in range(60):
    mid=(lo+hi)/2; lo,hi=(lo,mid) if run(mid)['val']>0 else (mid,hi)
json.dump(dict(Y=Y,base=base,sens=sens,be=mid,rev_aloj=rev_aloj,cmv=cmv,fse=fse,pes=pes,fee=[f*x for f,x in zip(FEE_Y,rev)],rn=RN,js_rev=JS_REV,js_cost=JS_COST,vent_pa=VENT_PA,vent_j=VENT_J,spa=SPA_COST),open('model_js.json' if JS else 'model.json','w'))
for k in 'rev ebitda dep ebit juros rl serv_div dscr divida caixa fcff'.split(): print(k,[round(x/1000) if k!='dscr' else (round(x,2) if x else None) for x in base[k]])
print('VAL',round(base['val']),'TIR',round(base['tir']*100,2),'inv0',base['inv0'])
print(json.dumps(sens,indent=0)); print('breakeven revf',mid)
