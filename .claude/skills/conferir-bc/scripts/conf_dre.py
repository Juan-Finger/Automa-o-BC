# protótipo da conferência DRE (soma da Principal) x A01, por linha e mês, com causa provável
import json, openpyxl, sys, os, warnings, re, datetime as dt, collections
warnings.filterwarnings('ignore')
f=sys.argv[1]; tol=1.0
u=os.path.basename(f).split(' 26')[0]
wf=openpyxl.load_workbook(f, read_only=False)            # fórmulas (linha 4 da Principal)
wv=openpyxl.load_workbook(f, read_only=True, data_only=True)
def tabela(nomes):
    for n in nomes:
        for ws in wf.worksheets:
            if n in ws.tables: return ws.title, ws.tables[n].ref
    return None, None
def ler(nomes):
    aba,ref=tabela(nomes)
    if not aba: return None,None
    ws=wv[aba]; ws.reset_dimensions(); rows=list(ws[ref]); h=[str(c.value).strip() if c.value is not None else '' for c in rows[0]]
    return h,[[c.value for c in r] for r in rows[1:]]
num=lambda x: x if isinstance(x,(int,float)) and not isinstance(x,bool) else 0.0
mes=lambda x: (x.year,x.month) if hasattr(x,'year') else None
# Principal
P=wf['Principal']; r1=[c.value for c in P[1]]; r2=[c.value for c in P[2]]; r3=[str(c.value).strip() if c.value else '' for c in P[3]]
f4=[str(c.value) if c.value is not None else '' for c in P[4]]
hP,RP=ler(['RESULT_novo'])
iC=hP.index('COMPETENCIA'); iK=hP.index('CHAVE'); iCli=hP.index('CLIENTE'); iPes=hP.index('PESSOAS') if 'PESSOAS' in hP else None
linhas=[i for i,h in enumerate(r3) if isinstance(r1[i],str) and r1[i].startswith('=') and h]
nomes_lin=set(r3[i] for i in linhas)
def refs(fm): return re.findall(r"\[#This Row\],\[([^\]]+)\](?::\[([^\]]+)\])?", fm)
def total(i):
    fm=f4[i]
    if any(k in fm.upper() for k in ('SUMIF','HLOOKUP','OFFSET','VLOOKUP','INDEX(')): return False
    return any(a in nomes_lin and a!=r3[i] for a,b in refs(fm))
# A01
A=wv['A01']; A.reset_dimensions(); arows=list(A.iter_rows(min_row=1,max_row=200,max_col=14,values_only=True))
meses=[mes(x) for x in arows[0][1:13]]
a01={}
for r in arows[1:]:
    if r[0] and str(r[0]).strip() not in a01: a01[str(r[0]).strip()]=r[1:13]
# DRE = soma da Principal por mês
dre=collections.defaultdict(float); chaves=collections.defaultdict(set); pes=collections.defaultdict(float); multi=collections.defaultdict(bool); nPm=collections.Counter()
for r in RP:
    m=mes(r[iC])
    if not m: continue
    nPm[m]+=1; chaves[m].add(str(r[iK]).strip().lower())
    if iPes is not None: pes[m]+=num(r[iPes])
    if str(r[iCli]).strip().upper()=='MULTILOG': multi[m]=True
    for i in linhas:
        j=hP.index(r3[i]) if r3[i] in hP else None
        if j is not None: dre[(r3[i],m)]+=num(r[j])
todas=set().union(*chaves.values())
# fontes de lançamento direto
hCD,RCD=ler(['C_Diretos']); hR,RR=ler(['T_ROL','_RAZAO','_ROL'])
def ix(h,*ns):
    if not h: return None
    d0=h.index('Documento') if 'Documento' in h else 0
    return next((i for n in ns for i in range(d0,len(h)) if h[i]==n),None)
sem=collections.defaultdict(lambda:[0,0.0]); totCD=collections.defaultdict(float)     # (linha, mês) -> lançamentos sem cliente na Principal
if hCD:
    c,v,k,cat,cli=ix(hCD,'Competência'),ix(hCD,'Valor'),ix(hCD,'CHAVE'),ix(hCD,'CSP - VARIAVEL'),ix(hCD,'CLIENTE')
    for r in RCD:
        if c is None or len(r)<=max(c,v,k,cat): continue
        m=mes(r[c]);
        if not m: continue
        totCD[(str(r[cat]).strip().upper(),m)]+=num(r[v])
        if str(r[k]).strip().lower() not in todas:
            ind = str(r[cli]).strip().upper()=='INDIRETO' if cli is not None else False
            key=(str(r[cat]).strip().upper(),m,'IND' if ind else 'CD'); sem[key][0]+=1; sem[key][1]+=num(r[v])
if hR:
    c,v,k,ng,tp=ix(hR,'Competência'),ix(hR,'Valor'),ix(hR,'CHAVE'),ix(hR,'Nome da conta gerencial'),ix(hR,'TIPO')
    T={'CAN':'CANCELAMENTO','TRI':'TRIBUTOS','DES':'DESCONTO E ABATIMENTOS'}
    for r in RR:
        if c is None or len(r)<=max(c,v,k): continue
        m=mes(r[c])
        if not m or str(r[k]).strip().lower() in chaves[m]: continue
        alvo = T.get(str(r[tp]).strip().upper()) if tp is not None and str(r[tp]).strip().upper() in T else (str(r[ng]).strip().upper() if ng is not None else '')
        key=(alvo,m,'ROL'); sem[key][0]+=1; sem[key][1]+=num(r[v])
br=lambda x: f'{x:,.2f}'.replace(',','X').replace('.',',').replace('X','.')
def causa(i,m,d,av,dv):
    f=f4[i].upper(); t=str(r2[i] or ''); nome=r3[i].upper(); c=[]
    pct=f'{dv/av*100:.1f}%' if av else '-'
    if nPm[m]==0: return 'a Principal não tem linhas deste mês'
    temPes='[PESSOAS]' in f or '@PESSOAS]' in f
    temROL=any(x in f for x in ('T_ROL[','_RAZAO[','_ROL['))
    temPCLD='PCLD' in f or 'PECLD' in f
    if temPCLD: c.append('PECLD: a aba PECLD não bate com a A01 neste mês (ver a conferência PECLD no LOG_BC)')
    if 'C_DIRETOS[' in f:
        a=sem.get((nome,m,'CD'))
        if a: c.append(f'C_DIRETOS: {a[0]} lançamento(s) sem cliente na Principal ({br(a[1])})')
        b=sem.get((nome,m,'IND'))
        if b and not temPes: c.append(f'C_DIRETOS: {b[0]} lançamento(s) INDIRETO, que esta coluna não rateia ({br(b[1])})')
        if not temPCLD and 'A01' not in f and not temROL:
            tt=totCD.get((nome,m),0.0)
            if abs(av-tt)>tol: c.append(f'a C_DIRETOS tem {br(tt)} desta linha no mês e a A01 {br(av)}: faltam lançamentos na aba')
    if temROL:
        b=sem.get((nome,m,'ROL'))
        if b: c.append(f'ROL: {b[0]} lançamento(s) sem cliente na Principal ({br(b[1])})')
    if temPes and abs(pes[m]-1)>0.0005: c.append(f'PESSOAS da Principal soma {pes[m]*100:.1f}% no mês')
    if 'MULTILOG' in f and not multi[m]: c.append('a Principal não tem a linha MULTILOG neste mês')
    if f.replace(' ','') in ('=0','0',''): c.append(f'a coluna da Principal é =0 (rateio {t}) e a A01 tem valor: rever com o FP&A')
    if not c and 'OCUPA' in f: c.append(f'o rateio de ocupação soma {pct} no mês (confira a aba OCUPAÇÃO)')
    if not c and 'ROL DO M' in f: c.append(f'o rateio pela ROL soma {pct} no mês')
    if not c and 'A01' in f: c.append(f'o rateio da A01 soma {pct} no mês')
    return '; '.join(c) or 'sem causa identificada: confira a fórmula da coluna na Principal'
mBC=max(m for m in nPm)  # mês do BC ~ último mês com Principal
det=[]
for i in linhas:
    if total(i): continue
    nome=r3[i]
    if nome not in a01: continue
    for k,m in enumerate(meses):
        if not m or m>mBC: continue
        av=num(a01[nome][k]); dv=dre[(nome,m)]; d=av-dv
        if abs(d)>tol: det.append((m,nome,str(r2[i]),av,dv,d,causa(i,m,d,av,dv)))
det.sort(key=lambda x:(x[0],-abs(x[5])))
cur=[x for x in det if x[0]==mBC]; ant=collections.Counter(x[0] for x in det if x[0]<mBC)
print(f'## {u} | mês {mBC[1]:02d}/{mBC[0]} | {"FECHADO" if not cur else "PENDENTE: %d linha(s)"%len(cur)} | meses anteriores com diferença: {dict((f"{a[1]:02d}/{a[0]}",n) for a,n in sorted(ant.items())) or "-"}')
for m,n,t,av,dv,d,c in sorted(cur,key=lambda x:-abs(x[5]))[:8]: print(f'   {n[:34]:34} {t[:18]:18} A01 {br(av):>15} DRE {br(dv):>15} dif {br(d):>13} | {c}')

top=sorted(cur,key=lambda x:-abs(x[5]))
falta=' | '.join(f"{n} ({br(d)}): {c}" for m,n,t,av,dv,d,c in top[:5])+(f" | e mais {len(cur)-5} linha(s): ver CONFERENCIA_DETALHE" if len(cur)>5 else '')
antTxt=', '.join(f"{a[1]:02d}/{a[0]} ({n})" for a,n in sorted(ant.items()))
json.dump(dict(u=u,sit='FECHADO' if not cur else 'PENDENTE',mes=f'{mBC[0]}-{mBC[1]:02d}',n=len(cur),dif=sum(x[5] for x in cur),ant=antTxt,falta=falta,
  det=[(u,f'{m[0]}-{m[1]:02d}',n,t,av,dv,d,c) for m,n,t,av,dv,d,c in sorted(det,key=lambda x:(-x[0][0],-x[0][1]))]),open(sys.argv[2],'w'),ensure_ascii=False,default=str)
