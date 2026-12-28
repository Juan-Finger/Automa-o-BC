#!/usr/bin/env python3
"""Compara a estrutura dos BCs: abas, tabelas e de onde vem o rateio de pessoas (coluna PESSOAS da Principal)
e o driver de cada coluna CSP. Uso: estrutura_bcs.py "<pasta>/*.xlsx" [--colunas "PESSOAS,CSP - Pessoas,..."]
Lê abas/tabelas direto do XML (rápido) e só a linha 3/4 da Principal. Não imprime dados de pessoas."""
import openpyxl, sys, glob, os, re, zipfile, warnings, collections
warnings.filterwarnings('ignore')
PADRAO = ['PESSOAS', 'CSP - Pessoas', 'PPR', 'CSP - Combustível', 'CSP - MOD Terceiros', 'CSP - Fretes', 'CSP - Insumos', 'COM - PCLD']

def unidade(f):
    return re.split(r' \d{4}(_| |\.)', os.path.basename(f))[0]

def abas_tabelas(f):
    z = zipfile.ZipFile(f)
    wbx = z.read('xl/workbook.xml').decode('utf8')
    rels = z.read('xl/_rels/workbook.xml.rels').decode()
    alvo = {m.group(1): m.group(2) for m in re.finditer(r'<Relationship [^>]*?Id="([^"]+)"[^>]*?Target="([^"]+)"', rels)}
    alvo.update({m.group(2): m.group(1) for m in re.finditer(r'<Relationship [^>]*?Target="([^"]+)"[^>]*?Id="([^"]+)"', rels)})
    out = collections.OrderedDict()
    for m in re.finditer(r'<sheet [^>]*?name="([^"]+)"[^>]*?r:id="([^"]+)"', wbx):
        nome, rid = m.group(1).replace('&amp;', '&'), m.group(2)
        p = 'xl/' + alvo[rid].lstrip('/').replace('xl/', '')
        rp = p.replace('worksheets/', 'worksheets/_rels/') + '.rels'
        tabs = []
        if rp in z.namelist():
            for t in re.findall(r'Target="([^"]*tables/[^"]+)"', z.read(rp).decode()):
                tx = z.read('xl/tables/' + t.split('/')[-1]).decode('utf8')
                dn = re.search(r'displayName="([^"]+)"', tx); rf = re.search(r' ref="([^"]+)"', tx)
                tabs.append(f'{dn.group(1)}({rf.group(1)})')
        out[nome] = tabs
    return out

def driver(fm):
    fm = str(fm); d = []
    if re.search(r'C_Diretos\[CHAVE\],\s*RESULT_novo\[\[#This Row\],\[CHAVE\]\]', fm): d.append('C_Diretos por cliente')
    if 'INDIRETO' in fm: d.append('INDIRETO rateado')
    if '[PESSOAS]' in fm: d.append('× PESSOAS')
    if re.search(r'\[(Nova )?Ocupa', fm): d.append('× Ocupação')
    if 'A01' in fm: d.append('A01')
    return ', '.join(d) or fm[:80]

def fonte_pessoas(fm):
    fm = str(fm); f = []
    for t, n in (('T_MOP', '% MO UNIDADE (T_MOP)'), ('PESSOAS UNIDADE', 'PESSOAS UNIDADE (quadro × salário médio)'),
                 ('QUADRO_OP', 'QUADRO_OP (quadro × salário médio)'), ('T_PessoalClientes', 'PESSOAL CLIENTES (folha por CC + PP)'),
                 ('T_ROL', 'ROL (%MOV)'), ('Pessoas', 'PESSOAS (folha por centro de custo)')):
        if t in fm and n not in f: f.append(n)
    m = re.search(r'DATE\((\d{4}),(\d+),1\)', fm)
    return ' / '.join(f) + (f' — T_MOP a partir de {m.group(1)}.{int(m.group(2)):02d}' if m else '')

def main():
    arqs = sorted(glob.glob(sys.argv[1]))
    cols = PADRAO
    if '--colunas' in sys.argv: cols = [c.strip() for c in sys.argv[sys.argv.index('--colunas') + 1].split(',')]
    todas = collections.OrderedDict(); info = {}
    for f in arqs:
        u = unidade(f); at = abas_tabelas(f); info[u] = {'abas': at}
        for a in at: todas.setdefault(a, 0); todas[a] += 1
        wb = openpyxl.load_workbook(f, read_only=True, data_only=False)
        p = wb['Principal']; p.reset_dimensions()
        r3 = next(p.iter_rows(min_row=3, max_row=3, values_only=True)); r4 = next(p.iter_rows(min_row=4, max_row=4, values_only=True))
        info[u]['cab'] = [h for h in r3 if h]
        info[u]['f'] = {str(h).strip(): fm for h, fm in zip(r3, r4) if h}
        wb.close(); print(u, 'ok', file=sys.stderr, flush=True)
    us = list(info)
    print('# Abas por BC (✓ = tem)\n')
    print('| aba | ' + ' | '.join(us) + ' |'); print('|---' * (len(us) + 1) + '|')
    for a, n in sorted(todas.items(), key=lambda x: -x[1]):
        print(f'| {a} ({n}) | ' + ' | '.join('✓' if a in info[u]['abas'] else '' for u in us) + ' |')
    print('\n# Fonte do % de PESSOAS na Principal\n')
    for u in us:
        fm = info[u]['f'].get('PESSOAS', '(sem coluna PESSOAS)')
        print(f'- **{u}**: {fonte_pessoas(fm)}\n  `{fm}`')
    print('\n# Driver de cada coluna da Principal\n')
    print('| coluna | ' + ' | '.join(us) + ' |'); print('|---' * (len(us) + 1) + '|')
    for c in cols:
        if c == 'PESSOAS': continue
        print(f'| {c} | ' + ' | '.join(driver(info[u]['f'][c]) if c in info[u]['f'] else '—' for u in us) + ' |')
    base = set(info[us[0]]['cab']) if us else set()
    print('\n# Colunas da Principal que só existem em algumas unidades\n')
    cont = collections.Counter(h for u in us for h in set(info[u]['cab']))
    for h, n in sorted(cont.items(), key=lambda x: x[1]):
        if n < len(us): print(f'- {h}: ' + ', '.join(u for u in us if h in info[u]['cab']))

if __name__ == '__main__':
    main()
