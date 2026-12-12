"""Gera o Painel de Metas da Regional ES a partir do Relatório de Vendas LPA.

Uso: python3 -I build.py <relatorio.xlsx> <data dd/mm/aaaa> <pins.json> <saida index.html> [--hist <pasta>] [--rank <ranking.json>] [--pos <positivação.xlsb>]

--hist <pasta>: pasta com os fechamentos já extraídos por historico.py (AAAA-MM.json.gz), para o
filtro de período da aba Trocas. Essa pasta fica FORA do repositório (não é criptografada).

Saída: <saida index.html> + pasta dados/ ao lado, com um arquivo criptografado por acesso.
O pins.json guarda as senhas e NUNCA deve ir para o repositório.
"""
import sys, zlib, json, os, re, base64, hashlib, secrets, gzip, glob
import openpyxl
from cryptography.hazmat.primitives.ciphers.aead import AESGCM

args = sys.argv[1:]
HIST_DIR = None
if '--hist' in args:
    i = args.index('--hist')
    if i + 1 >= len(args):
        sys.exit(__doc__)
    HIST_DIR = args[i + 1]
    del args[i:i + 2]
POS_PATH = None
if '--pos' in args:   # planilha "Positivação Cliente 2026 - <MÊS>.xlsb" (aba Positivação)
    i = args.index('--pos')
    if i + 1 >= len(args):
        sys.exit(__doc__)
    POS_PATH = args[i + 1]
    del args[i:i + 2]
RANK_PATH = None
if '--rank' in args:  # ranking Brasil da campanha (json local, fora do repositório)
    i = args.index('--rank')
    if i + 1 >= len(args):
        sys.exit(__doc__)
    RANK_PATH = args[i + 1]
    del args[i:i + 2]
if len(args) != 4:
    sys.exit(__doc__)
SRC, DATA_REL, PINS_PATH, OUT = args
if not re.fullmatch(r'\d{2}/\d{2}/\d{4}', DATA_REL):
    sys.exit(f'ERRO: data "{DATA_REL}" fora do formato dd/mm/aaaa')

HERE = os.path.dirname(os.path.abspath(__file__))
REGIONAL = 'REGIONAL ES'
SUP = 'ALEX PORTES'                                   # linhas deste "vendedor" são CDs / carga fechada
GERAL = ['ALEX PORTES', 'MARCELO FIALHO']             # acesso à regional inteira
SUPS_ACESSO = ['BIANCA RICCI', 'LEONARDO JUNCA', 'MOYSES BADARO']  # cada um vê só a própria supervisão
# supervisões de OUTRAS regionais com acesso próprio (só a supervisão dele; sem Campanha; sem histórico de meses).
# Ficam separadas: não entram nos números, filtros nem conferência da Regional ES.
SUPS_FORA = {'LUCIANO REIS': 'LUCIANO REIS (coordenador)'}   # MG 4 · coordenador de key account (pedido do Alex, 12/12/2026)
ITER = 250000

COLS = ['REGIONAL', 'SUPERVISÃO', 'VENDEDOR', 'REDE', 'CODIGO', 'LOJA', 'FAMILIA', 'CATEGORIA', 'SKU',
        'META CAIXA', 'VENDA FAT CAIXA', 'CARTEIRA - CX',
        'META R$', 'VENDA R$', 'DEV R$', 'DEV SAC R$', 'TROCA R$', 'TROCA SAC R$', 'PEDIDOS ABERTOS R$',
        'META KG', 'VENDA KG', 'DEV KG', 'DEV SAC KG', 'TROCA KG', 'TROCA SAC KG', 'PEDIDOS ABERTOS KG']

wb = openpyxl.load_workbook(SRC, read_only=True, data_only=True)
for aba in ('FAT+VOL', 'Plan1'):
    if aba not in wb.sheetnames:
        sys.exit(f'ERRO: o relatório não tem a aba "{aba}". Abas: {wb.sheetnames}')

r1 = next(wb['FAT+VOL'].iter_rows(max_row=1, values_only=True))
try:
    dia, dias = int(r1[4]), int(r1[5])
    assert 0 <= dia <= dias and 28 <= dias <= 31
except Exception:
    sys.exit(f'ERRO: não achei dia/dias do mês na aba FAT+VOL (linha 1, colunas E e F): {r1[:8]}')

it = wb['Plan1'].iter_rows(values_only=True)
hdr = [str(h).strip() if h is not None else '' for h in next(it)]
ix = {h: i for i, h in enumerate(hdr)}
faltam = [c for c in COLS if c not in ix]
if faltam:
    sys.exit(f'ERRO: a aba Plan1 mudou; colunas não encontradas: {faltam}')


def num(v):
    try:
        return float(v or 0)
    except (TypeError, ValueError):
        return 0.0


def txt(v, vazio='(SEM NOME)'):
    """Limpa tabs, espaços duplos e espaços especiais que vêm do sistema."""
    s = re.sub(r'\s+', ' ', str(v if v is not None else '').replace('\xa0', ' ')).strip()
    return s or vazio


def cod_loja(v):
    try:
        return str(int(float(v)))
    except (TypeError, ValueError):
        return txt(v, '?')


# ---- Campanha Anual: pilares do mês (mesma regra do template; regras em claude/campanha-anual-2026.md) ----
import datetime
_d = datetime.date(int(DATA_REL[6:]), int(DATA_REL[3:5]), int(DATA_REL[:2])) - datetime.timedelta(days=1)
MES_CP = _d.month   # mês do faturado no relatório
POTES = {'MANTEIGA', 'REQUEIJÃO', 'CREAM CHEESE', 'CREMES DE QUEIJO', 'COTTAGE'}
APERITIVOS = {'PROVOLONE', 'COALHO', 'MINAS MEIA-CURA (VAREJO)', 'MINAS PADRAO'}


def pilares_de(cat, sku):
    ks = []
    if cat in POTES:
        ks.append('pot')
    if cat == 'QUEIJOS FATIADOS':
        ks.append('fat')
    if cat == 'IOGURTE' and (7 <= MES_CP <= 9 or MES_CP == 12 or re.search(r'NATURAL|TRIPLO ZERO|WHEY', sku)):
        ks.append('iog')
    if MES_CP <= 3:
        var = cat == 'BEBIDA WHEY'
    elif 7 <= MES_CP <= 9:
        var = cat == 'BEBIDA WHEY' or (cat == 'IOGURTE' and 'WHEY' in sku)
    else:
        var = cat in APERITIVOS
    if var:
        ks.append('var')
    return ks


PTS = {'pot': 30, 'fat': 30, 'iog': 30, 'var': 10}
if MES_CP == 12:   # especial dezembro (empresa, 04/12/2026): Potes e Iogurtes (todos) valem o dobro
    PTS.update(pot=60, iog=60)
camp = {'sup': {}, 'vend': {}, 'reg': {}}   # nome -> pilar -> [meta R$, venda líquida R$], Brasil inteiro
reg_de = {'sup': {}, 'vend': {}}            # regional de cada supervisor/vendedor (pela maior meta)

rows = []
rows_fora = []   # linhas das SUPS_FORA (outras regionais)
for r in it:
    if RANK_PATH:
        for _t, _c in (('sup', 'SUPERVISÃO'), ('vend', 'VENDEDOR')):
            _r = reg_de[_t].setdefault(txt(r[ix[_c]]), {})
            _g = txt(r[ix['REGIONAL']])
            _r[_g] = _r.get(_g, 0) + num(r[ix['META R$']]) + 1e-9
        _ks = pilares_de(txt(r[ix['CATEGORIA']]), str(r[ix['SKU']] or '').upper())
        if _ks:
            g = lambda c: num(r[ix[c]])
            _m = g('META R$')
            _l = g('VENDA R$') - g('DEV R$') - g('DEV SAC R$') - g('TROCA R$') - g('TROCA SAC R$')
            for _t, _n in (('sup', txt(r[ix['SUPERVISÃO']])), ('vend', txt(r[ix['VENDEDOR']])), ('reg', txt(r[ix['REGIONAL']]))):
                for _k in _ks:
                    _a = camp[_t].setdefault(_n, {}).setdefault(_k, [0.0, 0.0])
                    _a[0] += _m
                    _a[1] += _l
    _fora = txt(r[ix['REGIONAL']], '') != REGIONAL
    if _fora and txt(r[ix['SUPERVISÃO']]) not in SUPS_FORA:
        continue
    g = lambda c: num(r[ix[c]])
    cx = [g('META CAIXA'), g('VENDA FAT CAIXA'), g('CARTEIRA - CX')]
    val = [g('META R$'), g('VENDA R$'), g('DEV R$') + g('DEV SAC R$'), g('TROCA R$'), g('PEDIDOS ABERTOS R$'),
           g('META KG'), g('VENDA KG'), g('DEV KG') + g('DEV SAC KG') + g('TROCA KG') + g('TROCA SAC KG'),
           g('PEDIDOS ABERTOS KG'), g('TROCA SAC R$')]
    if not any(cx) and not any(val):
        continue
    vend = txt(r[ix['VENDEDOR']])
    sku = str(r[ix['SKU']] or '')
    cod, _, nome = sku.partition('|')
    (rows_fora if _fora else rows).append(dict(
        v=vend if (vend != SUP or _fora) else 'ALEX PORTES (CDs / carga fechada)',
        sup=txt(r[ix['SUPERVISÃO']]), rede=txt(r[ix['REDE']]),
        lcod=cod_loja(r[ix['CODIGO']]), lnome=txt(r[ix['LOJA']]),
        cat=txt(r[ix['CATEGORIA']]), fam=txt(r[ix['FAMILIA']], 'OUTROS'),
        scod=txt(cod, '') if nome else '', sku=txt(nome or cod), cx=cx, val=val))
if not rows:
    sys.exit(f'ERRO: nenhuma linha da {REGIONAL} na aba Plan1')

# ---- histórico de trocas (fechamentos mensais) ----
MES_ATUAL = f'{DATA_REL[6:10]}-{DATA_REL[3:5]}'
hist = []
if HIST_DIR:
    arqs = sorted(glob.glob(os.path.join(HIST_DIR, '*.json.gz')))
    if not arqs:
        sys.exit(f'ERRO: nenhum fechamento (AAAA-MM.json.gz) na pasta {HIST_DIR}')
    for a in arqs:
        h = json.load(gzip.open(a, 'rt', encoding='utf-8'))
        com_troca = {}
        for x in h['rows']:
            x['mes'] = h['mes']
            for c in ('mr', 'dr', 'mk', 'vk', 'dk'):   # fechamentos extraídos antes de 08/12/2026 não têm estes campos
                x.setdefault(c, 0.0)
            if x['v'] == SUP:
                x['v'] = 'ALEX PORTES (CDs / carga fechada)'
            if x['tr'] or x['tsac']:
                hist.append(x)
            else:   # produtos sem troca: só a venda importa, somada por loja/categoria (arquivo menor)
                # iogurte: separa whey e natural/triplo zero (pilares da Campanha usam o nome do produto)
                su = str(x.get('sku', '')).upper()
                grp = ('(demais iogurtes WHEY)' if 'WHEY' in su else
                       '(demais iogurtes NATURAL/TRIPLO ZERO)' if ('NATURAL' in su or 'TRIPLO ZERO' in su) else
                       '(demais produtos)') if x['cat'] == 'IOGURTE' else '(demais produtos)'
                k = (x['sup'], x['v'], x['rede'], x['lcod'], x['cat'], x['fam'], grp)
                o = com_troca.setdefault(k, dict(x, scod='', sku=grp, vr=0.0, tr=0.0, tsac=0.0,
                                                 mr=0.0, dr=0.0, mk=0.0, vk=0.0, dk=0.0))
                for c in ('vr', 'mr', 'dr', 'mk', 'vk', 'dk'):
                    o[c] += x[c]
        hist.extend(com_troca.values())
hist_fora = [x for x in hist if x['sup'] in SUPS_FORA]       # outras regionais: só no acesso delas
hist = [x for x in hist if x['sup'] not in SUPS_FORA]
MESES = sorted({x['mes'] for x in hist} | {MES_ATUAL})
ATUAL_NO_HIST = any(x['mes'] == MES_ATUAL for x in hist)

# Lojas diferentes com o mesmo nome (códigos diferentes) NÃO podem ser somadas:
# a loja é identificada pelo código; o nome ganha o código quando é repetido.
nomes_por_cod = {}
for x in rows + rows_fora + sorted(hist + hist_fora, key=lambda x: x['mes'], reverse=True):   # nome atual primeiro
    nomes_por_cod.setdefault(x['lcod'], x['lnome'])
cods_por_nome = {}
for c, n in nomes_por_cod.items():
    cods_por_nome.setdefault(n, set()).add(c)
for x in rows + rows_fora + hist + hist_fora:
    n = nomes_por_cod[x['lcod']]
    x['loja'] = f"{n} (cód. {x['lcod']})" if len(cods_por_nome[n]) > 1 else n
    x['skey'] = x['scod'] or x['sku']       # produto identificado pelo código


# ---- positivação de clientes (planilha separada; opcional) ----
POS = None
if POS_PATH:
    from python_calamine import CalamineWorkbook
    _wb = CalamineWorkbook.from_path(POS_PATH)
    for _aba in ('PLANIFICADOR', 'PROPOSTA META POR VENDEDOR'):
        if _aba not in _wb.sheet_names:
            sys.exit(f'ERRO: positivação sem a aba {_aba}')
    _lim = lambda t: ' '.join(str(t).split())
    _vnome = lambda t: _lim(str(t).split(' - ')[0])     # "IARA ALICE - ALEX PORTES" -> IARA ALICE
    _pl = _wb.get_sheet_by_name('PLANIFICADOR').to_python()
    _hi = next((i for i, r in enumerate(_pl[:15]) if 'Cod.' in [_lim(x) for x in r]), None)
    if _hi is None:
        sys.exit('ERRO: positivação: cabeçalho do PLANIFICADOR (Cod.) não encontrado')
    _H = [_lim(x) for x in _pl[_hi]]
    for c in ('Cod.', 'Nome Fantasia', 'Cidade', 'Micro Região', 'Vendedor', 'Supervisor', 'GerRegional'):
        if c not in _H:
            sys.exit(f'ERRO: positivação: coluna {c} não encontrada no PLANIFICADOR')
    _ix = {c: _H.index(c) for c in _H if c}
    _meses = [c for c in _H[_ix['GerRegional'] + 1:] if c]     # OUT, NOV, DEZ (o último é o mês atual)
    if not _meses:
        sys.exit('ERRO: positivação: colunas dos meses não encontradas')
    _im = _H.index(_meses[-1])
    _atual = ''
    for r in _pl[:_hi]:
        for j, x in enumerate(r):
            if 'ATUALIZADO' in str(x).upper() and j + 1 < len(r) and r[j + 1] != '':
                _atual = r[j + 1]
    _atual = _atual.strftime('%d/%m/%Y') if hasattr(_atual, 'strftime') else str(_atual)
    _rede_cod = {x['lcod']: x['rede'] for x in rows + rows_fora}
    _cli = []
    _pmes = lambda x: str(x).strip() not in ('', '0', '0.0')
    _inat = 0
    for r in _pl[_hi + 1:]:
        _xf = _lim(r[_ix['GerRegional']]) != REGIONAL
        if (_xf and _lim(r[_ix['Supervisor']]) not in SUPS_FORA) or r[_ix['Cod.']] == '':
            continue
        # cliente ativo = comprou em pelo menos um dos meses da planilha (ex.: OUT, NOV, DEZ); inativo não entra (pedido do Alex)
        if not any(_pmes(r[_H.index(m)]) for m in _meses):
            _inat += 1
            continue
        cod = str(int(float(r[_ix['Cod.']])))
        _cli.append(dict(cod=cod, nome=_lim(r[_ix['Nome Fantasia']]), cid=_lim(r[_ix['Cidade']]).title(),
                         rede=_rede_cod.get(cod) or _lim(r[_ix['Micro Região']]),
                         v=_vnome(r[_ix['Vendedor']]), sup=_lim(r[_ix['Supervisor']]),
                         ok=1 if _pmes(r[_im]) else 0, x=_xf))
    _pp = _wb.get_sheet_by_name('PROPOSTA META POR VENDEDOR').to_python()
    _hp = next((i for i, r in enumerate(_pp[:15]) if 'META' in [_lim(x) for x in r] and 'VENDEDOR' in [_lim(x) for x in r]), None)
    if _hp is None:
        sys.exit('ERRO: positivação: cabeçalho da PROPOSTA META POR VENDEDOR não encontrado')
    _HP = [_lim(x) for x in _pp[_hp]]
    _jR, _jS, _jV, _jM = (_HP.index(c) for c in ('REGIONAL', 'SUPERVISOR', 'VENDEDOR', 'META'))
    _jP = next(j for j, c in enumerate(_HP) if c.startswith('CLIENTES POSITIVADOS'))
    _met, _tsup, _treg = [], {}, None
    for r in _pp[_hp + 1:]:
        if r[_jM] == '':
            continue
        # linhas "Total": a planilha conta cliente distinto (o mesmo cliente com 2 vendedores conta 1 vez)
        if _lim(r[_jR]) == REGIONAL + ' Total':
            _treg = [int(float(r[_jM])), int(float(r[_jP] or 0))]
        if _lim(r[_jS]).endswith(' Total') and (_lim(r[_jR]) == REGIONAL or _lim(r[_jS])[:-6] in SUPS_FORA):
            _tsup[_lim(r[_jS])[:-6]] = [int(float(r[_jM])), int(float(r[_jP] or 0))]
        _xf = _lim(r[_jR]) != REGIONAL
        if (_xf and _lim(r[_jS]) not in SUPS_FORA) or not _lim(r[_jV]) or 'Total' in _lim(r[_jS]):
            continue
        _met.append(dict(v=_vnome(r[_jV]), sup=_lim(r[_jS]), meta=int(float(r[_jM])), pos=int(float(r[_jP] or 0)), x=_xf))
    if not _met:
        sys.exit('ERRO: positivação: nenhuma meta da regional encontrada')
    POS = dict(at=_atual, mes=_meses[-1], meses=_meses, cli=_cli, met=_met, tsup=_tsup, treg=_treg)
    _sem = sorted({x['v'] for x in _met if not x['x']} - {x['v'] for x in rows})
    print(f'    positivação {POS["mes"]} (atualizada {_atual}): regional meta {_treg[0] if _treg else "?"} · '
          f'positivados {_treg[1] if _treg else "?"} · ' + ' · '.join(f'{k} {v[1]}/{v[0]}' for k, v in sorted(_tsup.items()))
          + f' · {len(_cli)} clientes ativos ({sum(c["ok"] for c in _cli)} positivados; {_inat} inativos fora)'
          + (f' · sem venda no relatório: {", ".join(_sem)}' if _sem else ''))


def pos_de(pred, totais=None):
    if not POS:
        return None
    _pred = pred
    pred = lambda x: _pred(x) and (not x['x'] or x['sup'] in SUPS_FORA and totais == x['sup'])   # outras regionais só no acesso delas
    # totais oficiais da planilha (cliente distinto): só para gestão — 'reg' = regional inteira, ou o nome do supervisor
    t = None
    if totais == 'reg':
        t = dict(r=POS['treg'], s=POS['tsup'])
    elif totais:
        t = dict(s={totais: POS['tsup'][totais]} if totais in POS['tsup'] else {})
    # metas: [vendedor, supervisão, meta, positivados] · clientes: [código, nome, cidade, rede, vendedor, supervisão, positivado 0/1]
    return dict(at=POS['at'], mes=POS['mes'], meses=POS['meses'], t=t,
                m=[[x['v'], x['sup'], x['meta'], x['pos']] for x in POS['met'] if pred(x)],
                c=sorted([[x['cod'], x['nome'], x['cid'], x['rede'], x['v'], x['sup'], x['ok']] for x in POS['cli'] if pred(x)],
                         key=lambda c: (c[3], c[1])))


def pack(rs, hs, with_vend, posf=None, post=None):
    tudo = rs + hs
    lojas = sorted({x['loja'] for x in tudo})
    rede_da = {x['loja']: x['rede'] for x in hs}
    rede_da.update({x['loja']: x['rede'] for x in rs})          # rede atual vale mais
    sk = {x['skey']: (x['sku'], x['scod']) for x in tudo}
    skeys = sorted(sk, key=lambda k: (sk[k][0], k))
    fams = sorted({x['fam'] for x in tudo}); cats = sorted({x['cat'] for x in tudo})
    vends = sorted({x['v'] for x in tudo}); sups = sorted({x['sup'] for x in tudo})
    M = {m: i for i, m in enumerate(MESES)}
    L, S, F, C, V, P = ({k: i for i, k in enumerate(a)} for a in (lojas, skeys, fams, cats, vends, sups))
    # linha: 0 loja, 1 categoria, 2 produto, 3 meta cx, 4 venda cx, 5 carteira cx, 6 família,
    #        7 meta R$, 8 venda R$, 9 devolução R$, 10 troca R$ (sem SAC), 11 carteira R$,
    #        12 meta KG, 13 venda KG, 14 dev+troca KG, 15 carteira KG, 16 troca SAC R$, [17 vendedor, 18 supervisão]
    d = [[L[x['loja']], C[x['cat']], S[x['skey']]] + [round(v, 2) for v in x['cx']] + [F[x['fam']]]
         + [round(v, 2) for v in x['val']]
         + ([V[x['v']], P[x['sup']]] if with_vend else []) for x in rs]
    # histórico: 0 mês, 1 loja, 2 categoria, 3 produto, 4 família, 5 venda R$, 6 troca R$, 7 troca SAC R$,
    #            8 meta R$, 9 devolução R$, 10 meta KG, 11 venda KG, 12 dev+troca KG, [13 vendedor, 14 supervisão]
    h = [[M[x['mes']], L[x['loja']], C[x['cat']], S[x['skey']], F[x['fam']],
          round(x['vr'], 2), round(x['tr'], 2), round(x['tsac'], 2),
          round(x['mr'], 2), round(x['dr'], 2), round(x['mk'], 2), round(x['vk'], 2), round(x['dk'], 2)]
         + ([V[x['v']], P[x['sup']]] if with_vend else []) for x in hs]
    return dict(fams=fams, lojas=lojas, redes=[rede_da[l] for l in lojas],
                skus=[sk[k][0] for k in skeys], cods=[sk[k][1] for k in skeys], cats=cats,
                vends=vends if with_vend else None, sups=sups if with_vend else None, d=d,
                meses=MESES, mesAtual=M[MES_ATUAL], atualNoHist=ATUAL_NO_HIST, h=h,
                pos=pos_de(posf, post) if posf else None)


pins = json.load(open(PINS_PATH, encoding='utf-8')) if os.path.exists(PINS_PATH) else {}
vendedores = sorted({x['v'] for x in rows if not x['v'].startswith(SUP) and not x['v'].startswith('INATIVO')})
novos = [v for v in vendedores + GERAL + SUPS_ACESSO if v not in pins]
for v in novos:
    pins[v] = f"{secrets.randbelow(900000) + 100000}"
if novos:
    json.dump(pins, open(PINS_PATH, 'w', encoding='utf-8'), ensure_ascii=False, indent=1)


def enc(obj, senha):
    salt, iv = secrets.token_bytes(16), secrets.token_bytes(12)
    key = hashlib.pbkdf2_hmac('sha256', senha.encode(), salt, ITER, 32)
    comp = zlib.compress(json.dumps(obj, ensure_ascii=False, separators=(',', ':')).encode(), 9)
    b = lambda x: base64.b64encode(x).decode()
    return dict(s=b(salt), i=b(iv), c=b(AESGCM(key).encrypt(iv, comp, None)))


# vendedores que também veem outros vendedores (visão de gestão só desse grupo; pedido do Alex, 08/12/2026)
VEND_EXTRA = {'VITOR ARAUJO': ['JUNIOR PAULO', 'JADSON RAMOS']}


def pack_vend(v):
    grupo = {v, *VEND_EXTRA.get(v, [])}
    return pack([x for x in rows if x['v'] in grupo], [x for x in hist if x['v'] in grupo], v in VEND_EXTRA,
                lambda p: p['v'] in grupo)


blobs = {v: enc(pack_vend(v), pins[v]) for v in vendedores}
# ranking Brasil da campanha (arquivo local, nunca no repositório): vai só dentro do arquivo criptografado do Alex
RANK = json.load(open(RANK_PATH, encoding='utf-8')) if RANK_PATH else None
_pa = pack(rows, hist, True, lambda p: True, 'reg')
if RANK:
    def _pts(d):
        t = 0
        for k, (m, l) in d.items():
            if m > 0:
                p = l / m
                t += PTS[k] if p >= 1 else (PTS[k] / 2 if p >= .9 else 0)
        return t
    RANK['mes'] = {'mes': MES_CP, **{t: {n: _pts(d) for n, d in camp[t].items()} for t in camp}}
    RANK['regde'] = {t: {n: max(c, key=c.get) for n, c in reg_de[t].items()} for t in reg_de}
    _pa['rank'] = RANK
    print(f'    campanha {MES_CP:02d}: pontos do mês calculados para {len(camp["sup"])} supervisores e {len(camp["vend"])} vendedores (Brasil)')
blobs['ALEX PORTES (supervisor)'] = enc(_pa, pins['ALEX PORTES'])
# vendedores que também veem o ranking Brasil da campanha (pedido do Alex, 01/12/2026)
RANK_VEND = ['IGOR ZAMPIRO', 'BRENDA SOUZA', 'VITOR ARAUJO', 'EDSAN MARA', 'ELIEZER FRAG', 'CARLOS LACER']  # +4 em 08/12/2026
RANK_SUP = ['BIANCA RICCI']   # supervisores que também veem o ranking (01/12-02/12/2026)
if RANK:
    for _v in RANK_VEND:
        if _v in blobs:
            _pv = pack_vend(_v)
            _pv['rank'] = RANK
            blobs[_v] = enc(_pv, pins[_v])
blobs['MARCELO FIALHO (gerente)'] = enc(pack(rows, hist, True, lambda p: True, 'reg'), pins['MARCELO FIALHO'])
for sp in SUPS_ACESSO:
    _ps = pack([x for x in rows if x['sup'] == sp], [x for x in hist if x['sup'] == sp], True, lambda p, sp=sp: p['sup'] == sp, sp)
    if RANK and sp in RANK_SUP:
        _ps['rank'] = RANK
    blobs[sp + ' (supervisor)'] = enc(_ps, pins[sp])

for sp, acesso in SUPS_FORA.items():
    _rf = [x for x in rows_fora if x['sup'] == sp]
    if not _rf:
        print(f'ATENÇÃO: {sp} (outra regional) não apareceu no relatório; acesso "{acesso}" não foi gerado')
        continue
    if sp not in pins:
        # não cria senha sozinho (trocaria a senha que a pessoa já recebeu): o acesso fica de fora até a senha estar no pins.json
        print(f'ATENÇÃO: {acesso} sem senha no pins.json — acesso NÃO gerado (acrescente "{sp}" com a senha da skill metas-es)')
        continue
    blobs[acesso] = enc(pack(_rf, [x for x in hist_fora if x['sup'] == sp], True, lambda p, sp=sp: p['sup'] == sp, sp), pins[sp])
    _m = sum(x['val'][0] for x in _rf); _v = sum(x['val'][1] for x in _rf)
    print(f'    {acesso}: {len({x["v"] for x in _rf})} vendedores · meta R$ {_m:,.0f} · venda R$ {_v:,.0f}')

ddir = os.path.join(os.path.dirname(os.path.abspath(OUT)), 'dados')
os.makedirs(ddir, exist_ok=True)
for f in os.listdir(ddir):
    os.remove(os.path.join(ddir, f))
files = {}
for i, (nome, b) in enumerate(blobs.items()):
    files[nome] = f'dados/d{i:02d}.json'
    json.dump(b, open(os.path.join(ddir, f'd{i:02d}.json'), 'w'))
ordem = sorted(blobs, key=lambda n: (('(' in n), n))   # vendedores primeiro, depois gestão
# supervisão de cada vendedor (o painel usa para o calendário de fechamento: Grande Vitória seg/qui, interior qui)
_vs = {}
for x in rows:
    _vs.setdefault(x['v'], {}).setdefault(x['sup'], 0)
    _vs[x['v']][x['sup']] += x['val'][0] + 1e-9
vsup = {v: max(c, key=c.get) for v, c in _vs.items() if v in vendedores}
meta_pub = dict(data=DATA_REL, dia=dia, dias=dias, iter=ITER, nomes=ordem, files=files, ver=secrets.token_hex(4), vsup=vsup,
                posAt=POS['at'] if POS else None)   # data da planilha de positivação publicada
html = open(os.path.join(HERE, 'template.html'), encoding='utf-8').read()
if '/*__META__*/null' not in html:
    sys.exit('ERRO: template.html sem o marcador de dados')
open(OUT, 'w', encoding='utf-8').write(html.replace('/*__META__*/null', json.dumps(meta_pub, ensure_ascii=False)))
# versão publicada: o painel aberto pelo ícone do celular confere este arquivo e recarrega sozinho quando muda
json.dump({'ver': meta_pub['ver'], 'data': DATA_REL}, open(os.path.join(os.path.dirname(os.path.abspath(OUT)), 'versao.json'), 'w'))

# ---- conferência (comparar com o Excel antes de publicar) ----
print(f'OK  relatório {DATA_REL} · dia {dia}/{dias} · {len(rows)} linhas · {len(vendedores)} vendedores · '
      f'{len(blobs)} acessos · {len({x["loja"] for x in rows})} lojas')
tot = {}
for x in rows:
    t = tot.setdefault(x['sup'], [0, 0, 0]); t[0] += x['val'][0]; t[1] += x['val'][1]; t[2] += x['cx'][0]
for s in sorted(tot):
    print(f'    {s:<16} meta R$ {tot[s][0]:>13,.0f} · venda R$ {tot[s][1]:>12,.0f} · meta cx {tot[s][2]:>9,.0f}')
print(f'    {"REGIONAL":<16} meta R$ {sum(t[0] for t in tot.values()):>13,.0f}')
if hist:
    print(f'    histórico de trocas: {", ".join(sorted({x["mes"] for x in hist}))} · {len(hist)} linhas'
          + (' · o mês do relatório já tem fechamento (a aba Trocas usa o fechamento)' if ATUAL_NO_HIST else ''))
    ht = {}
    for x in hist:
        t = ht.setdefault((x['mes'], x['sup']), [0, 0]); t[0] += x['vr']; t[1] += x['tr']
    for (m, sp), t in sorted(ht.items()):
        if sp == SUP:
            print(f'    {m} {sp:<16} venda R$ {t[0]:>12,.0f} · troca R$ {t[1]:>10,.0f}')
if novos:
    print('ATENÇÃO  senhas novas criadas (avisar o Alex e guardar na skill):', {v: pins[v] for v in novos})
sem_acesso = sorted({x['sup'] for x in rows} - set(GERAL) - set(SUPS_ACESSO))
if sem_acesso:
    print('ATENÇÃO  supervisão nova sem acesso próprio:', sem_acesso)
