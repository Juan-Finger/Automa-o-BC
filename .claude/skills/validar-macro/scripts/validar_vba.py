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
