#!/usr/bin/env python3
"""Conferência de UM BC num mês: erros de fórmula, clientes '??', % de pessoas fechando 100%,
C_Diretos sem cliente, PECLD (T_PCLD x A01 x Principal). Usa os valores calculados salvos no arquivo
(abra e salve no Excel depois de mexer, senão os números são os da última gravação).
Uso: conferir_bc.py "<BC>.xlsx" AAAA.MM"""
import openpyxl, sys, re, collections, warnings, datetime as dt
warnings.filterwarnings('ignore')
ERROS = ('#REF!', '#N/A', '#N/D', '#DIV/0!', '#VALUE!', '#VALOR!', '#NAME?', '#NOME?', '#NUM!')

def tabela(wb_f, wb_v, nome):
    for ws in wb_f.worksheets:
        if nome in ws.tables:
            ref = ws.tables[nome].ref
            a, b = ref.split(':')
            from openpyxl.utils.cell import coordinate_from_string as cf, column_index_from_string as ci
            (c1, r1), (c2, r2) = cf(a), cf(b)
            wsv = wb_v[ws.title]
            dados = [list(r) for r in wsv.iter_rows(min_row=r1, max_row=r2, min_col=ci(c1), max_col=ci(c2), values_only=True)]
            return [str(h).strip() if h is not None else '' for h in dados[0]], dados[1:]
    return None, None

def col(h, *nomes):
    for n in nomes:
        if n in h: return h.index(n)
    return None

def main():
    f, mes = sys.argv[1], sys.argv[2]
    ano, m = map(int, mes.split('.')); ini = dt.datetime(ano, m, 1)
    wf = openpyxl.load_workbook(f, data_only=False)      # precisa das tabelas (não read_only)
    wv = openpyxl.load_workbook(f, data_only=True)
    ok, atn = [], []
    # 1. erros de fórmula por aba
    cont = collections.Counter()
    for ws in wv.worksheets:
        for r in ws.iter_rows(values_only=True):
            for v in r:
                if isinstance(v, str) and v in ERROS: cont[(ws.title, v)] += 1
    if cont: atn.append('Erros de fórmula: ' + '; '.join(f'{a} {e} ×{n}' for (a, e), n in cont.most_common(15)))
    else: ok.append('Nenhum erro de fórmula nos valores salvos')
    # 2. Principal do mês
    h, d = tabela(wf, wv, 'RESULT_novo')
    jc, jcli = col(h, 'COMPETENCIA'), col(h, 'CLIENTE')
    lin = [r for r in d if isinstance(r[jc], dt.datetime) and r[jc] == ini]
    jp = col(h, 'PESSOAS')
    if not lin: atn.append(f'Principal sem linhas de {mes}')
    else:
        ok.append(f'Principal: {len(lin)} clientes em {mes}')
        q = [r[jcli] for r in lin if r[jcli] in ('??', None, '')]
        if q: atn.append(f'Principal: {len(q)} linha(s) com CLIENTE vazio/??')
        if jp is not None:
            s = sum(r[jp] for r in lin if isinstance(r[jp], (int, float)))
            (ok if abs(s - 1) < 0.001 else atn).append(f'PESSOAS soma {s:.4f} em {mes} (deve ser 1,0000)')
    # 3. T_MOP
    hm, dm = tabela(wf, wv, 'T_MOP')
    usa_mop = False
    if jp is not None and lin:
        hf, df = tabela(wf, wf, 'RESULT_novo')
        usa_mop = 'T_MOP' in str(df[0][jp])
    if hm and not usa_mop:
        ok.append('% MO UNIDADE existe mas a coluna PESSOAS da Principal não usa (conferência do T_MOP pulada)')
    elif hm:
        jc2, jp2, jn2 = col(hm, 'COMPETENCIA'), col(hm, '%'), col(hm, 'CLIENTE')
        lm = [r for r in dm if isinstance(r[jc2], dt.datetime) and r[jc2] == ini]
        if lm:
            s = sum(r[jp2] for r in lm if isinstance(r[jp2], (int, float)))
            (ok if abs(s - 1) < 0.001 else atn).append(f'% MO UNIDADE: {len(lm)} clientes, soma {s:.4f}')
            q = [r for r in lm if r[jn2] == '??']
            if q: atn.append(f'% MO UNIDADE: {len(q)} cliente(s) "??" (falta no NOMES)')
            chaves = {(r[jc], r[jcli]) for r in lin}
            fora = [r[jn2] for r in lm if (r[jc2], r[jn2]) not in chaves and r[jn2] not in ('', None)]
            if fora: atn.append(f'% MO UNIDADE: {len(fora)} cliente(s) que não estão na Principal do mês — o % deles some')
        else: atn.append(f'% MO UNIDADE existe mas não tem {mes}')
    # 4. C_Diretos sem cliente
    hc, dc = tabela(wf, wv, 'C_Diretos')
    if hc:
        jcm, jv, jn, jcl, jct = col(hc, 'Competência'), col(hc, 'Valor'), col(hc, 'NOME', 'NOME CLIENTE', 'NOME Cliente'), col(hc, 'CLIENTE'), col(hc, 'Código Conta', 'cód Conta')
        lc = [r for r in dc if isinstance(r[jcm], dt.datetime) and r[jcm] == ini]
        if jn is None: atn.append('C_Diretos sem coluna NOME')
        else:
            sem = [r for r in lc if r[jn] in (None, '')]
            por = collections.defaultdict(lambda: [0, 0.0])
            for r in sem: por[r[jct] if jct is not None else '?'][0] += 1; por[r[jct] if jct is not None else '?'][1] += r[jv] or 0
            (atn if sem else ok).append(f'C_Diretos {mes}: {len(lc)} linhas, {len(sem)} sem cliente' + (': ' + '; '.join(f'{k} {n} lin {v:,.2f}' for k, (n, v) in por.items()) if sem else ''))
            if jcl is not None:
                inv = [r for r in lc if r[jn] not in (None, '') and isinstance(r[jcl], str) and r[jcl] in ERROS + ('??',)]
                if inv: atn.append(f'C_Diretos {mes}: {len(inv)} linha(s) com NOME que não existe no NOMES_SAP')
    # 5. PECLD: T_PCLD x A01 x Principal
    hp, dp = tabela(wf, wv, 'T_PCLD')
    a01 = wv['A01'] if 'A01' in wv.sheetnames else None
    alvo = None
    if a01 is not None:
        for r in a01.iter_rows(min_row=1, max_row=300, max_col=13, values_only=True):
            if isinstance(r[0], str) and r[0].strip().upper() == 'COM - PCLD':
                alvo = r[m] if isinstance(r[m], (int, float)) else None; break
    tp = None
    if hp:
        jcm, jv = col(hp, '.Período', '.Periodo', 'Período', 'Competência', 'Competencia', 'Mês', 'Data Proc.'), col(hp, '.Valor', 'Valor')
        if jcm is not None and jv is not None:
            tp = sum(r[jv] for r in dp if isinstance(r[jcm], dt.datetime) and r[jcm].year == ano and r[jcm].month == m and isinstance(r[jv], (int, float)))
    jpc = col(h, 'COM - PCLD')
    pr = sum(r[jpc] for r in lin if isinstance(r[jpc], (int, float))) if jpc is not None else None
    txt = f'PECLD {mes}: A01 {alvo if alvo is None else f"{alvo:,.2f}"} | T_PCLD {tp if tp is None else f"{tp:,.2f}"} | Principal {pr if pr is None else f"{pr:,.2f}"}'
    if alvo is not None and pr is not None and abs(alvo - pr) < 1: ok.append(txt)
    else: atn.append(txt + ' — se a Principal difere da T_PCLD, procure clientes "??" na T_PCLD/NOMES')
    # 5b. cada coluna da Principal com o mesmo nome de uma linha da A01: soma do mês deve bater
    if a01 is not None and lin:
        linhas_a01 = {}
        for r in a01.iter_rows(min_row=1, max_row=140, max_col=13, values_only=True):
            if isinstance(r[0], str) and r[0].strip() and r[0].strip() not in linhas_a01 and isinstance(r[m], (int, float)):
                linhas_a01[r[0].strip()] = r[m]
        dif = []
        for j, nome in enumerate(h):
            if nome in linhas_a01 and nome != 'COM - PCLD':
                sp = sum(r[j] for r in lin if isinstance(r[j], (int, float)))
                if abs(sp - linhas_a01[nome]) > 1: dif.append(f'{nome}: A01 {linhas_a01[nome]:,.2f} x Principal {sp:,.2f} (dif {sp - linhas_a01[nome]:,.2f})')
        if dif: atn.append(f'Principal x A01 em {mes} — {len(dif)} coluna(s) não batem: ' + '; '.join(dif))
        else: ok.append(f'Principal x A01 em {mes}: todas as colunas com linha na A01 batem')
    # 6. NOMES duplicados
    hn, dn = tabela(wf, wv, 'NOMES_SAP')
    if hn:
        c = collections.Counter(str(r[0]).strip().upper() for r in dn if r[0])
        dup = [k for k, n in c.items() if n > 1]
        if dup: atn.append(f'NOMES_SAP: {len(dup)} nome(s) DE duplicado(s) (o PROCV pega o 1º): ' + ', '.join(dup[:8]))
    print(f'# Conferência {f.split("/")[-1]} — {mes}\n')
    for x in atn: print('ATENÇÃO', x)
    for x in ok: print('OK     ', x)

if __name__ == '__main__':
    main()
