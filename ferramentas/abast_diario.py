#!/usr/bin/env python3
"""Prepara a carga diaria de abastecimentos da plataforma Raguife Frota.

Uso: python3 abast_diario.py CTA.xls VELOE.csv AAAA-MM-DD(ini) AAAA-MM-DD(fim) saida.txt

Fontes: CTA Smart (relatorio Abastecimentos .xls) = somente diesel INTERNO;
        Veloe (Analise de Consumo .csv)           = diesel externo + Arla.
Gera um texto compacto com codigo de verificacao, lido por abastAutoCarregar() na
plataforma, e imprime o resumo do periodo. Requer pandas e xlrd.
"""
import re, sys, json, unicodedata
import pandas as pd

FAIXA = {'D': (4, 9), 'A': (.8, 6)}     # igual a ABAST_FAIXA_RL da plataforma
ALVO  = {'D': (6, 8.5), 'A': (1.5, 5)}  # so corrige a virgula se cair aqui

def num(v):
    if isinstance(v, (int, float)): return 0.0 if v != v else float(v)
    s = re.sub(',+', ',', str(v).strip())
    try: return float(s.replace('.', '').replace(',', '.')) if ',' in s else float(s)
    except ValueError: return 0.0

def asc(s):
    s = unicodedata.normalize('NFD', '' if s is None or s != s else str(s))
    return re.sub(r'[^A-Za-z0-9 .\-/&]', '', s.encode('ascii', 'ignore').decode()).strip()

def placa(s): return re.sub(r'[^A-Z0-9]', '', str(s).upper())
def f(x): return ('%.2f' % x).rstrip('0').rstrip('.')

def coluna(cols, *testes):
    for t in testes:
        for c in cols:
            if t(c.lower()): return c
    raise SystemExit('Coluna nao encontrada. Colunas do arquivo: ' + ' | '.join(cols))

def operacao(c):
    c = re.sub(r'\s+', ' ', str(c)).upper()
    for k, v in (('HORSE', 'H'), ('BOM DESPACHO', 'B'), ('MANUTEN', 'M'), ('TERCEIRO', 'T'), ('PET', 'P'), ('AQUA', 'A'), ('RAGUIFE', 'R')):
        if k in c: return v
    return 'S'

def ler_cta(arq):
    d = pd.read_excel(arq); d.columns = [str(c).strip() for c in d.columns]; c = list(d.columns)
    o = pd.DataFrame({
        'placa': d['Placa'].map(placa),
        'dt': pd.to_datetime(d[coluna(c, lambda x: x.startswith('data/hora in'))], dayfirst=True, errors='coerce'),
        'q': d[coluna(c, lambda x: 'volume' in x)].map(num), 'v': d[coluna(c, lambda x: 'custo total' in x)].map(num),
        'km': d[coluna(c, lambda x: x.startswith('dist'))].map(num), 'odo': d[coluna(c, lambda x: 'odometro' in x)].map(num),
        'comb': d[coluna(c, lambda x: 'combust' in x)].astype(str).str.upper(),
        'posto': d['Posto'].fillna('').astype(str).str.upper(), 'tanque': d['Tanque'].fillna('').astype(str),
        'bomba': d['Bomba'].fillna('').astype(str), 'enc': d['Encerrante Final'].map(num)})
    inter = o.posto.str.contains('RAGUIFE') | (o.tanque != '')
    die = o.comb.str.contains('S10|S500|DIESEL')
    return o[inter & die & (o.q > 0) & o.dt.notna()].copy()

def ler_veloe(arq):
    b = open(arq, 'rb').read()
    try: b.decode('utf-8'); enc = 'utf-8-sig'
    except UnicodeDecodeError: enc = 'latin-1'
    d = pd.read_csv(arq, sep=';', encoding=enc, dtype=str)
    if d.shape[1] < 5: d = pd.read_csv(arq, encoding=enc, dtype=str)
    d.columns = [x.strip() for x in d.columns]; c = list(d.columns)
    tt = next((x for x in c if 'tipo' in x.lower() and 'transa' in x.lower()), None)
    ec = coluna(c, lambda x: x in ('nome ec', 'nome do ec'))
    o = pd.DataFrame({
        'placa': d[coluna(c, lambda x: x in ('placa', 'placa do veículo', 'placa do veiculo'))].map(placa),
        'dt': pd.to_datetime(d[coluna(c, lambda x: 'data' in x and 'hora' in x)], dayfirst=True, errors='coerce'),
        'perfil': d[coluna(c, lambda x: 'perfil' in x)].fillna('').str.upper(),
        'merc': d[coluna(c, lambda x: x == 'mercadoria')].fillna('').str.upper(),
        'q': d[coluna(c, lambda x: 'qtd' in x, lambda x: 'quantidade' in x)].map(num),
        'v': d[coluna(c, lambda x: x == 'valor total original', lambda x: x.startswith('valor da transa'))].map(num),
        'km': d[coluna(c, lambda x: x == 'km/hr percorrido')].map(num),
        'op': d[coluna(c, lambda x: x.startswith('descri') and 'custo' in x and ('placa' in x or 've' in x) and 'motorista' not in x)].map(operacao),
        'ec': d[ec].map(asc),
        'cid': d[coluna(c, lambda x: x in ('cidade ec', 'cidade do ec'))].map(asc),
        'uf': d[coluna(c, lambda x: x in ('uf ec', 'estado do ec'))].map(asc)})
    o['int'] = o.ec.str.upper().str.contains('RAGUIFE')
    if tt: o['int'] = o['int'] | d[tt].fillna('').str.upper().str.contains('INTERNO')
    return o[o.dt.notna()].copy()

def corrigir(q, v, t):
    """Devolve (litros, situacao). O valor total nunca muda."""
    if q <= 0: return q, 'conferir'
    lo, hi = FAIXA[t]; a, b = ALVO[t]; x = v / q
    if lo <= x <= hi: return q, 'ok'
    k = [k for k in (.01, .1, 10, 100) if a <= x / k <= b]
    return (round(q * k[0], 2), 'corrigido') if len(k) == 1 else (q, 'conferir')

def fnv(s):
    h = 0x811c9dc5
    for ch in s: h = ((h ^ ord(ch)) * 0x01000193) & 0xffffffff
    return '%08x' % h

def main():
    cta, vel, ini, fim, saida = sys.argv[1:6]
    a, b = pd.Timestamp(ini), pd.Timestamp(fim) + pd.Timedelta(days=1)
    C = ler_cta(cta); C = C[(C.dt >= a) & (C.dt < b)].sort_values('dt')
    V = ler_veloe(vel); V = V[(V.dt >= a) & (V.dt < b)].sort_values('dt')
    V = V[~V.perfil.str.contains('LEVE') & V.merc.str.contains('DIESEL|ARLA')]
    dv = V[V.int & V.merc.str.contains('DIESEL')]; V = V.drop(dv.index)
    linhas, postos, aten = [], {}, []
    corpo, tot = [], {}
    def soma(k, q, v):
        n, x, y = tot.get(k, (0, 0, 0)); tot[k] = (n + 1, round(x + q, 2), round(y + v, 2))
    for r in C.itertuples():
        ok = r.q > 0 and FAIXA['D'][0] <= r.v / r.q <= FAIXA['D'][1]
        soma('diesel interno' if ok else 'diesel interno (conferir)', r.q, r.v)
        if not ok: aten.append(f'CTA {r.placa} {r.dt:%d/%m} {f(r.q)} L R$ {f(r.v)}: custo fora do normal')
        corpo.append(';'.join(['I', r.placa, f'{r.dt:%m%d%H%M}', f(r.q), f(r.v), f(r.km), f(r.odo)]))
    for r in V.itertuples():
        t = 'D' if 'DIESEL' in r.merc else 'A'; q, s = corrigir(r.q, r.v, t)
        tipo = 'N' if r.int else ('X' if t == 'A' else ('F' if 'ADIT' in r.merc else 'E'))
        p = 'POSTO INTERNO RAGUIFE 01||' if r.int else f'{r.ec}|{r.cid}|{r.uf}'
        i = postos.setdefault(p, len(postos))
        nome = {'N': 'arla interno', 'X': 'arla externo'}.get(tipo, 'diesel externo')
        soma(nome if s != 'conferir' else nome + ' (conferir)', q, r.v)
        if s != 'ok': aten.append(f'Veloe {r.placa} {r.dt:%d/%m} {r.merc.title()} {f(r.q)} L R$ {f(r.v)}: ' + (f'virgula corrigida para {f(q)} L' if s == 'corrigido' else 'preco fora da faixa, fica fora do calculo'))
        x = [tipo, r.placa, f'{r.dt:%m%d%H%M}', f(q), f(r.v), f(r.km), str(i), r.op]
        if s == 'corrigido': x.append(f(r.q))
        corpo.append(';'.join(x))
    linhas = ['P;' + p for p in postos] + corpo
    txt = '\n'.join(linhas)
    open(saida, 'w').write(f'H;{ini};{fim};{len(corpo)};{fnv(txt)}\n{txt}\n')
    enc = []
    for nome, g in C.groupby('bomba'):
        g = g.sort_values('enc')
        if len(g) > 1:
            gap = round(g.enc.iloc[-1] - g.enc.iloc[0] + g.q.iloc[0] - g.q.sum(), 2)
            enc.append(f'{nome[-5:]}: diferenca {gap} L')
    print(json.dumps({'periodo': [ini, fim], 'lancamentos': len(corpo), 'totais_por_fonte': {k: {'n': v[0], 'litros': v[1], 'valor': v[2]} for k, v in tot.items()},
        'encerrante_bombas': enc, 'diesel_interno_no_veloe_ignorado': len(dv), 'atencao': aten, 'tamanho_carga': len(txt)}, ensure_ascii=False, indent=1))

if __name__ == '__main__': main()
