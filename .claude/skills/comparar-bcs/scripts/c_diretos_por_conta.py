#!/usr/bin/env python3
"""Histórico da C_Diretos de cada BC: por conta e categoria CSP, quantas linhas, valor, quantas sem cliente,
e se a Principal usa essa categoria POR CLIENTE (SUMIFS na C_Diretos pela CHAVE) ou só rateia (A01 x driver).
Uso: c_diretos_por_conta.py "<pasta>/*.xlsx" [saida.json]   (só agregados: não imprime nomes de pessoas)"""
import openpyxl, sys, glob, os, collections, warnings, re, json
warnings.filterwarnings('ignore')
NOMES = ('NOME', 'NOME CLIENTE', 'NOME Cliente')

def unidade(f):
    return re.split(r' \d{4}(_| |\.)', os.path.basename(f))[0]

def principal_por_cliente(wb):
    """{categoria CSP: 'cliente' | 'rateio' | 'cliente+rateio'} lido da linha 4 da Principal"""
    p = wb['Principal']; p.reset_dimensions()
    r3 = next(p.iter_rows(min_row=3, max_row=3, values_only=True))
    r4 = next(p.iter_rows(min_row=4, max_row=4, values_only=True))
    out = {}
    for h, fm in zip(r3, r4):
        if not h or not isinstance(fm, str): continue
        cli = bool(re.search(r'C_Diretos\[CHAVE\]\s*,\s*RESULT_novo\[\[#This Row\],\s*\[CHAVE\]\]', fm))
        rat = bool(re.search(r"A01|INDIRETO|\[PESSOAS\]|Ocupa", fm.replace('C_Diretos[CHAVE]', '')))
        if 'C_Diretos' in fm or rat:
            out[str(h).strip()] = 'cliente+rateio' if cli and rat else 'cliente' if cli else 'rateio'
    return out

def main():
    res = {}
    for f in sorted(glob.glob(sys.argv[1])):
        u = unidade(f)
        wb = openpyxl.load_workbook(f, read_only=True, data_only=False)
        drv = principal_por_cliente(wb); wb.close()
        wb = openpyxl.load_workbook(f, read_only=True, data_only=True)
        ws = wb['C_DIRETOS']; ws.reset_dimensions()
        topo = list(ws.iter_rows(min_row=1, max_row=15, values_only=True))
        cand = [(sum(x is not None for x in r), i) for i, r in enumerate(topo) if r and 'Competência' in r and 'Valor' in r]
        if not cand: print(u, 'sem cabeçalho na C_DIRETOS', file=sys.stderr); continue
        hi = max(cand)[1]; h = list(topo[hi])        # pode haver um cabeçalho solto acima da tabela: fica o mais completo
        rows = ws.iter_rows(min_row=hi + 2, values_only=True)
        ix = {}
        for i, k in enumerate(h):
            if k and k not in ix: ix[str(k).strip()] = i          # 1ª ocorrência (há colunas repetidas fora da tabela)
        jc = next((ix[k] for k in ('Código Conta', 'cód Conta', 'Cod Conta') if k in ix), None)
        jn = next((ix[k] for k in NOMES if k in ix), None)
        jcsp = ix.get('CSP - VARIAVEL')
        st = collections.defaultdict(lambda: {'n': 0, 'v': 0.0, 'meses': set(), 'sem': 0, 'semv': 0.0, 'ind': 0, 'mlog': 0})
        for r in rows:
            if not r or r[ix['Competência']] in (None, '') or not hasattr(r[ix['Competência']], 'year'): continue
            conta = str(r[jc]) if jc is not None else '?'
            csp = str(r[jcsp]) if jcsp is not None and r[jcsp] not in (None, '') else '(sem categoria)'
            if csp.startswith('#'): csp = '(sem categoria: ' + csp + ')'
            v = r[ix['Valor']] if isinstance(r[ix['Valor']], (int, float)) else 0
            s = st[(conta, csp)]
            s['n'] += 1; s['v'] += v; s['meses'].add(r[ix['Competência']].strftime('%Y-%m'))
            nm = str(r[jn]).strip().upper() if jn is not None and r[jn] not in (None, '') else ''
            if not nm: s['sem'] += 1; s['semv'] += v
            elif nm == 'INDIRETO': s['ind'] += 1
            elif nm in ('MULTILOG', 'OCIOSIDADE'): s['mlog'] += 1
        res[u] = {'tem_nome': jn is not None, 'tem_csp': jcsp is not None, 'principal': drv,
                  'linhas': [{'conta': k[0], 'csp': k[1], 'uso_na_principal': drv.get(k[1], 'não encontrada'),
                              'n': s['n'], 'valor': round(s['v'], 2), 'meses': sorted(s['meses']),
                              'sem_cliente': s['sem'], 'valor_sem_cliente': round(s['semv'], 2),
                              'indireto': s['ind'], 'multilog': s['mlog']} for k, s in sorted(st.items())]}
        print(u, 'ok', file=sys.stderr, flush=True)
    if len(sys.argv) > 2: json.dump(res, open(sys.argv[2], 'w'), ensure_ascii=False, indent=1)
    for u, x in res.items():
        print(f'\n## {u}' + ('' if x['tem_nome'] else '  (C_Diretos SEM coluna NOME)') + ('' if x['tem_csp'] else '  (SEM coluna CSP - VARIAVEL)'))
        print('| conta | categoria CSP | uso na Principal | linhas | valor | meses | sem cliente (valor) | INDIRETO | MULTILOG |')
        print('|---|---|---|---|---|---|---|---|---|')
        for l in x['linhas']:
            m = l['meses']
            print(f"| {l['conta']} | {l['csp']} | {l['uso_na_principal']} | {l['n']} | {l['valor']:,.0f} | {m[0]}..{m[-1]} ({len(m)}) | {l['sem_cliente']} ({l['valor_sem_cliente']:,.0f}) | {l['indireto']} | {l['multilog']} |")

if __name__ == '__main__':
    main()
