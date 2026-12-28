#!/usr/bin/env python3
"""Valida arquivos .bas do VBA: cp1252/CRLF, blocos balanceados, APIs proibidas, dados sensíveis."""
import re, sys

PROIBIDOS = [r'\bShell\b', r'\bCreateObject\b', r'\bGetObject\b', r'\bADODB\b', r'\bWScript\b',
             r'^\s*(Public\s+|Private\s+)?Declare\b', r'\bScripting\.']
SENSIVEIS = [(r'[A-Za-z]:\\Users\\[^\\"\s]+', 'caminho de usuário'), (r'dados=[A-Za-z0-9%_-]{20,}', 'token do link do Plano'),
             (r'https?://(?!empresa\.)[\w-]+\.sharepoint\.com', 'link SharePoint real'), (r'[\w.+-]+@[\w-]+\.[\w.]+', 'e-mail'),
             (r'"I:\\', 'caminho de rede interno')]

def sem_comentario(l):
    out, aspas = [], False
    for i, ch in enumerate(l):
        if ch == '"': aspas = not aspas
        if ch == "'" and not aspas: break
        out.append(ch)
    s = ''.join(out)
    s = re.sub(r'"[^"]*"', '""', s)
    return re.sub(r'^\s*Rem\b.*', '', s, flags=re.I)

def sem_dim(s):
    """variáveis atribuídas sem Dim/parâmetro/variável de módulo (Option Explicit: 'Variável não definida')"""
    semc = sem_comentario
    KW=set('if then else elseif end for to step next do loop while wend until with select case each in set let get dim redim preserve private public function sub property exit goto on error resume new as and or not is mod like call const true false nothing empty null me byval byref optional static option explicit'.split())
    procs=set(); mod=set()
    for l in s:
        m=re.match(r'\s*(?:Private|Public)?\s*(?:Function|Sub|Property \w+)\s+(\w+)',semc(l))
        if m: procs.add(m.group(1).lower())
    for l in s:
        c=semc(l)
        if re.match(r'\s*(Private|Public)?\s*(Function|Sub|Property)\b',c): break
        m=re.match(r'\s*(?:Private|Public|Dim)\s+(?:Const\s+)?(.*)',c)
        if m:
            for p in re.split(r',(?![^(]*\))',m.group(1)):
                v=re.match(r'\s*(\w+)',p)
                if v: mod.add(v.group(1).lower())
    i=0; probs=[]
    while i<len(s):
        c=semc(s[i]); m=re.match(r'\s*(?:Private|Public)?\s*(?:Function|Sub|Property \w+)\s+(\w+)\s*\((.*)\)',c)
        if m:
            name=m.group(1); dec={name.lower()}
            for p in m.group(2).split(','):
                v=re.match(r'\s*(?:Optional\s+)?(?:ByVal\s+|ByRef\s+)?(\w+)',p)
                if v: dec.add(v.group(1).lower())
            j=i+1; lines=[]
            while j<len(s) and not re.match(r'\s*End (Function|Sub|Property)\b',semc(s[j])):
                lines.append((j+1,semc(s[j]))); j+=1
            for n,cc in lines:
                for d in re.finditer(r'\b(?:Dim|Static|Const)\s+(.*)',cc):
                    for p in re.split(r',(?![^(]*\))',d.group(1)):
                        v=re.match(r'\s*(\w+)',p)
                        if v: dec.add(v.group(1).lower())
            labels={re.match(r'\s*(\w+):',cc).group(1).lower() for n,cc in lines if re.match(r'\s*\w+:\s*$',cc)}
            for n,cc in lines:
                for st in re.split(r':(?=(?:[^"]*"[^"]*")*[^"]*$)',cc):
                    st=st.strip()
                    while True:
                        st2=re.sub(r'^(If .*? Then|Else)\s*','',st)
                        if st2==st: break
                        st=st2
                    m2=re.match(r'(Set\s+|For\s+(?:Each\s+)?)?(\w+)\s*(\([^=]*\))?\s*(=|\bIn\b)',st)
                    if m2 and not re.match(r'(ReDim|Call|Exit|End|Next|Loop|Do|Case|Select|With|GoTo|On|Resume|Debug|Erase|Kill|Name|Print|Mid\$?)\b',st,re.I):
                        t=m2.group(2).lower()
                        if t not in dec and t not in mod and t not in procs and t not in KW and t not in labels:
                            probs.append((n,name,m2.group(2)))
            i=j
        i+=1
    return probs

def validar(caminho):
    erros, avisos = [], []
    bruto = open(caminho, 'rb').read()
    try:
        txt = bruto.decode('cp1252')
        try:
            bruto.decode('utf-8')
            if re.search(rb'[\xc3][\x80-\xbf]', bruto): avisos.append('parece UTF-8 (Ã§/Ã£...): o Excel espera cp1252')
        except UnicodeDecodeError: pass
    except UnicodeDecodeError as e:
        txt = bruto.decode('utf-8', 'replace'); erros.append(f'não é cp1252: {e}')
    if b'\r\n' not in bruto: avisos.append('sem CRLF (o repositório guarda .bas com CRLF)')
    linhas = txt.replace('\r\n', '\n').split('\n')
    # junta continuações " _"
    logicas, buf, ini, cont = [], '', 0, 0
    for n, l in enumerate(linhas, 1):
        if not buf: ini, cont = n, 0
        c = sem_comentario(l)
        if re.search(r'\s_\s*$', c):
            buf += c.rstrip()[:-1] + ' '; cont += 1
            if cont > 24: erros.append(f'linha {ini}: mais de 24 continuações " _"')
            continue
        logicas.append((ini, buf + c)); buf = ''
    pilha = []
    abre = [('sub', r'^(Public\s+|Private\s+|Friend\s+)?(Static\s+)?Sub\s+\w+', r'^End\s+Sub\b'),
            ('function', r'^(Public\s+|Private\s+|Friend\s+)?(Static\s+)?Function\s+\w+', r'^End\s+Function\b'),
            ('property', r'^(Public\s+|Private\s+)?Property\s+(Get|Let|Set)\s+\w+', r'^End\s+Property\b'),
            ('with', r'^With\b', r'^End\s+With\b'), ('select', r'^Select\s+Case\b', r'^End\s+Select\b'),
            ('for', r'^For\b', r'^Next\b'), ('do', r'^Do\b', r'^Loop\b'), ('while', r'^While\b', r'^Wend\b'),
            ('type', r'^(Public\s+|Private\s+)?Type\s+\w+\s*$', r'^End\s+Type\b'),
            ('enum', r'^(Public\s+|Private\s+)?Enum\s+\w+', r'^End\s+Enum\b')]
    for n, l in logicas:
        for parte in [p.strip() for p in re.split(r':(?!=)', l) if p.strip()]:
            if re.match(r'^If\b', parte, re.I):
                if re.search(r'\bThen\s*$', parte, re.I): pilha.append(('if', n))
                continue
            if re.match(r'^End\s+If\b', parte, re.I):
                if not pilha or pilha[-1][0] != 'if': erros.append(f'linha {n}: End If sem If aberto ({pilha[-1] if pilha else "nada aberto"})')
                else: pilha.pop()
                continue
            if re.match(r'^(ElseIf|Else)\b', parte, re.I):
                if not pilha or pilha[-1][0] != 'if': erros.append(f'linha {n}: Else/ElseIf fora de If')
                continue
            for nome, ra, rf in abre:
                if re.match(rf, parte, re.I):
                    if not pilha or pilha[-1][0] != nome: erros.append(f'linha {n}: fecha {nome} mas o bloco aberto é {pilha[-1] if pilha else "nenhum"}')
                    else: pilha.pop()
                    break
                if re.match(ra, parte, re.I) and not re.match(r'^(Exit|End)\b', parte, re.I):
                    if nome in ('sub', 'function', 'property') and any(p[0] in ('sub', 'function', 'property') for p in pilha):
                        erros.append(f'linha {n}: {nome} começa dentro de outro procedimento (falta End?)')
                    pilha.append((nome, n)); break
        cod = l
        for p in PROIBIDOS:
            if re.search(p, cod, re.I): erros.append(f'linha {n}: uso proibido ({p.strip("^\\\\bs*()")}) — só VBA nativo')
    for nome, n in pilha: erros.append(f'linha {n}: {nome} aberto e nunca fechado')
    # nome repetido no módulo (procedimento x procedimento, ou x variável/constante de módulo): "Nome repetido encontrado"
    vistos, modulo = {}, True
    for n, l in enumerate(linhas, 1):
        cod = sem_comentario(l).strip()
        m = re.match(r'(?:(?:Private|Public|Friend)\s+)?(?:Static\s+)?(Function|Sub|Property\s+(?:Get|Let|Set))\s+(\w+)', cod, re.I)
        if m:
            modulo = False
            tipo, nome = m.group(1).split()[0].lower(), m.group(2).lower()
            chave = nome + ('|prop' if tipo == 'property' else '')
            if chave in vistos and not (tipo == 'property' and vistos[chave][1] == 'property'):
                erros.append(f'linha {n}: nome repetido "{m.group(2)}" (já declarado na linha {vistos[chave][0]}) — o VBA não compila')
            vistos.setdefault(chave, (n, tipo))
        elif modulo:
            m = re.match(r'(?:Private|Public|Dim|Global)\s+(?:Const\s+)?(.*)', cod, re.I)
            if m and not re.match(r'(?:Private|Public)\s+(?:Declare|Type|Enum)\b', cod, re.I):
                for parte in re.split(r',(?![^(]*\))', m.group(1)):
                    v = re.match(r'\s*(\w+)', parte)
                    if v:
                        k = v.group(1).lower()
                        if k in vistos: erros.append(f'linha {n}: nome repetido "{v.group(1)}" (já declarado na linha {vistos[k][0]})')
                        vistos.setdefault(k, (n, 'var'))
    for nome, (n, tipo) in list(vistos.items()):
        if nome.endswith('|prop') and nome[:-5] in vistos:
            erros.append(f'linha {n}: Property "{nome[:-5]}" com o mesmo nome de outro procedimento/variável')
    if re.search(r'(?im)^\s*Option Explicit', txt):
        for n, proc, var in sem_dim(linhas): erros.append(f'linha {n}: "{var}" sem Dim em {proc} (Option Explicit: Variável não definida)')
    for n, l in enumerate(linhas, 1):
        for p, o in SENSIVEIS:
            if re.search(p, l, re.I): erros.append(f'linha {n}: {o} no código (não pode ir ao repositório)')
    return erros, avisos

def main():
    ruim = False
    for c in sys.argv[1:] or ['base/modAtualizarBCs.bas']:
        e, a = validar(c)
        print(f'== {c}: {len(e)} erro(s), {len(a)} aviso(s)')
        for x in e: print('  ERRO ', x)
        for x in a: print('  aviso', x)
        ruim |= bool(e)
    sys.exit(1 if ruim else 0)

if __name__ == '__main__':
    main()
