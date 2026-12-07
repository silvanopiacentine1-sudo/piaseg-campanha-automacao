"""Campanha 2027 ("Arrancada de Vendas" 2026 -> 2027) — regras novas, módulo SEPARADO
da campanha 2025/2026 (montar_comparativo.py continua intocado e gera o painel antigo).

Regras (definidas pelo usuário em 2026-12-04):
- Pontuação POR SEGURADORA, por franqueado, por mês: crescimento do mês 2027 vs. o
  mesmo mês de 2026 naquela seguradora. Faixas iguais às de 2026:
  faixas do REGULAMENTO 2027 (PDF "Arrancada de Vendas 2027", 07/12/2026):
  superou 20% = 5 · superou 10% (até 20%) = 3 · base atingida (0% a 10%) = 1 · queda = 0.
- Série OURO (Allianz, Bradesco, HDI, Yelum, Porto Seguro, Zurich — o GRUPO inteiro:
  Azul e Itaú (todas as razões sociais) contam como Porto; Bradesco Saúde/Vida como Bradesco;
  HDI Seguros do Brasil como HDI) = pontos em DOBRO. Demais = série PRATA.
- Seguradora sem venda no mesmo mês de 2026 (sem base): precisa vender no mínimo
  R$ 5.000 no mês; atingindo, ganha a pontuação máxima (5 prata / 10 ouro).
- Meta mínima do franqueado continua: só pontua no mês quem vender >= R$ 30.000 no
  total do mês (todas as seguradoras somadas).
- Pontos do mês = soma dos pontos de todas as seguradoras.
- Apuração por trimestre (1ºT jan–mar, 2ºT abr–jun, 3ºT jul–set, 4ºT out–dez) + acumulado.
- Desempate: maior % de crescimento total do franqueado no período.
- Ramos e unidades excluídos: os mesmos da campanha 2026 (reaproveita carregar_de_caminho).

Privacidade: o JSON do painel público NÃO leva valores em R$, só %, pontos e flags.
Atingimentos que poderiam revelar um valor absoluto (% do mínimo de R$ 5 mil numa
seguradora nova, % da meta mínima de R$ 30 mil) são limitados a 100%.
"""
import os
import re

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

from montar_comparativo import (
    MESES_ORDEM, MES_DISPLAY, META_MINIMA, PASTA_ARRANCADA_BASE,
    PIPELINE_DIR, detectar_meses_com_backup, construir_crosswalk_grupo_divisao,
    carregar_de_caminho, ColunaFranqueadoAusente, normalizar,
    header_fill, header_font, border, total_fill,
)

PASTA_27 = PASTA_ARRANCADA_BASE + '/27'
ARQUIVO_BACKUP_27 = os.path.join(PIPELINE_DIR, 'arquivo_fonte_backup', '27')

META_MINIMA_SEGURADORA_NOVA = 5000
MULTIPLICADOR_OURO = 2

TRIMESTRES = [
    ('T1', '1º Trimestre', ['JANEIRO', 'FEVEREIRO', 'MARCO']),
    ('T2', '2º Trimestre', ['ABRIL', 'MAIO', 'JUNHO']),
    ('T3', '3º Trimestre', ['JULHO', 'AGOSTO', 'SETEMBRO']),
    ('T4', '4º Trimestre', ['OUTUBRO', 'NOVEMBRO', 'DEZEMBRO']),
]

# (palavra-chave no nome normalizado, nome de exibição, série). A ordem importa:
# "ITAU SEGUROS DE AUTO" (grupo Porto) precisa vir antes do "ITAU" genérico.
GRUPOS_SEGURADORA = [
    ('ITAU SEGUROS DE AUTO', 'Porto Seguro', 'ouro'),
    ('AZUL SEGUROS', 'Porto Seguro', 'ouro'),
    ('PORTO SEGURO', 'Porto Seguro', 'ouro'),
    ('BRADESCO', 'Bradesco', 'ouro'),
    ('HDI', 'HDI', 'ouro'),
    ('ALLIANZ', 'Allianz', 'ouro'),
    ('YELUM', 'Yelum', 'ouro'),
    ('LIBERTY', 'Yelum', 'ouro'),
    ('ZURICH', 'Zurich', 'ouro'),
    ('TOKIO MARINE', 'Tokio Marine', 'prata'),
    ('SUL AMERICA', 'SulAmérica', 'prata'),
    ('SULAMERICA', 'SulAmérica', 'prata'),
    ('MITSUI', 'Mitsui Sumitomo', 'prata'),
    ('SWISS RE', 'Swiss Re', 'prata'),
    ('ITAU', 'Porto Seguro', 'ouro'),  # Itaú inteiro soma no grupo Porto (decisão do usuário 2026-12-04)
    ('SUICA', 'Suíça', 'prata'),
    ('TOO SEGUROS', 'Too Seguros', 'prata'),
    ('BTG', 'BTG Pactual', 'prata'),
    ('AIG', 'AIG', 'prata'),
    ('AXA', 'AXA', 'prata'),
    ('GTA', 'GTA', 'prata'),
]

SIGLAS = {'AIG', 'AXA', 'BTG', 'GTA', 'HDI', 'BR'}


def grupo_seguradora(nome):
    """Nome da seguradora no relatório -> (nome do grupo para exibição, 'ouro'|'prata')."""
    if nome is None or (isinstance(nome, float) and pd.isna(nome)) or not str(nome).strip():
        return ('Não informada', 'prata')
    n = normalizar(nome)
    for chave, exib, serie in GRUPOS_SEGURADORA:
        if chave in n:
            return (exib, serie)
    primeira = re.split(r'[^A-Z0-9]+', n.strip())[0] or n
    return (primeira if primeira in SIGLAS else primeira.capitalize(), 'prata')


FAIXA_ALTA = 0.20   # "Superou acima 20%"
FAIXA_MEDIA = 0.10  # "Superou 10%"


def _pontos_faixa(var):
    if var > FAIXA_ALTA:
        return 5
    if var > FAIXA_MEDIA:
        return 3
    if var >= 0:
        return 1  # "Base atingida"
    return 0


def _agrupar(df):
    """{(franqueado, seguradora): (valor, serie)} a partir de uma base mensal já carregada."""
    if df is None or df.empty:
        return pd.DataFrame(columns=['UNIDADE_CURTA', 'SEG', 'SERIE', 'VALOR'])
    df = df.copy()
    col = df['SEGURADORA'] if 'SEGURADORA' in df.columns else pd.Series([None] * len(df), index=df.index)
    grupos = col.apply(grupo_seguradora)
    df['SEG'] = grupos.apply(lambda g: g[0])
    df['SERIE'] = grupos.apply(lambda g: g[1])
    return (df.groupby(['UNIDADE_CURTA', 'SEG', 'SERIE'])['PREMIO'].sum()
              .reset_index().rename(columns={'PREMIO': 'VALOR'}))


def calcular_mes(df_base, df_atual):
    """Pontuação de um mês. Retorna {franqueado: {...resumo, 'seguradoras': [...]}} com valores em R$
    (uso interno/Excel — o painel público só recebe o que montar_dados_dashboard deixa passar)."""
    gb = _agrupar(df_base).rename(columns={'VALOR': 'BASE'})
    ga = _agrupar(df_atual).rename(columns={'VALOR': 'ATUAL'})
    m = gb.merge(ga, on=['UNIDADE_CURTA', 'SEG', 'SERIE'], how='outer')
    m['BASE'] = pd.to_numeric(m['BASE'], errors='coerce').fillna(0.0)
    m['ATUAL'] = pd.to_numeric(m['ATUAL'], errors='coerce').fillna(0.0)

    resultado = {}
    for unidade, linhas in m.groupby('UNIDADE_CURTA'):
        total_base = float(linhas['BASE'].sum())
        total_atual = float(linhas['ATUAL'].sum())
        abaixo_meta = total_atual < META_MINIMA
        segs = []
        for _, r in linhas.iterrows():
            base, atual = float(r['BASE']), float(r['ATUAL'])
            mult = MULTIPLICADOR_OURO if r['SERIE'] == 'ouro' else 1
            # Base abaixo de R$ 5 mil (inclusive sem venda) = mesma regra da seguradora nova
            # (decisão do usuário em 2026-12-04): evita % absurdos sobre bases minúsculas.
            nova = base < META_MINIMA_SEGURADORA_NOVA
            if nova:
                if atual <= 0:
                    continue  # sem venda no mês corrente numa seguradora sem base relevante: não aparece
                var = (atual - base) / base if base > 0 else None  # só informativo (Excel)
                pts_faixa = 5 if atual >= META_MINIMA_SEGURADORA_NOVA else 0
                ating = atual / META_MINIMA_SEGURADORA_NOVA
            else:
                var = (atual - base) / base
                pts_faixa = _pontos_faixa(var)
                ating = atual / base
            pts_potencial = pts_faixa * mult
            segs.append({
                'seguradora': r['SEG'], 'serie': r['SERIE'], 'base': base, 'atual': atual,
                'var': var, 'nova': nova, 'ating': ating, 'pontos_faixa': pts_faixa,
                'mult': mult, 'pontos_potencial': pts_potencial,
                'pontos': 0 if abaixo_meta else pts_potencial,
            })
        segs.sort(key=lambda s: (s['serie'] != 'ouro', -s['pontos_potencial'], -s['atual'], s['seguradora']))
        resultado[unidade] = {
            'total_base': total_base, 'total_atual': total_atual,
            'var': (total_atual - total_base) / total_base if total_base > 0 else None,
            'abaixo_meta': abaixo_meta,
            'pontos': sum(s['pontos'] for s in segs),
            'pontos_potencial': sum(s['pontos_potencial'] for s in segs),
            'seguradoras': segs,
        }
    return resultado


def carregar(pasta_base, backup_base, pasta_atual, backup_atual, exigir_base=False):
    """Carrega os meses que existem na pasta do ano corrente (com par no ano-base).
    Retorna (meses, {mes: (df_base, df_atual)}). Mês do ano corrente sem par no ano-base
    é carregado com base vazia (tudo conta como seguradora nova) e gera AVISO."""
    if not os.path.isdir(pasta_atual):
        return [], {}
    meses_b, _ = detectar_meses_com_backup(pasta_base, backup_base)
    meses_a, _ = detectar_meses_com_backup(pasta_atual, backup_atual)
    if not meses_a:
        return [], {}
    crosswalk = construir_crosswalk_grupo_divisao(
        [c for cs in list(meses_b.values()) + list(meses_a.values()) for c in cs])
    meses, dados = [], {}
    for mes in MESES_ORDEM:
        if mes not in meses_a or (exigir_base and mes not in meses_b):
            continue
        try:
            df_a = carregar_de_caminho(meses_a[mes], crosswalk)
            if mes in meses_b:
                df_b = carregar_de_caminho(meses_b[mes], crosswalk)
            else:
                print(f"AVISO (campanha 2027): {MES_DISPLAY[mes]} não tem arquivo do ano-base — "
                      f"todas as seguradoras contam como novas.")
                df_b = None
        except ColunaFranqueadoAusente as e:
            print(f"AVISO (campanha 2027): {MES_DISPLAY[mes]} NÃO foi processado — {e}")
            continue
        meses.append(mes)
        dados[mes] = (df_b, df_a)
    return meses, dados


def apurar(meses, dados):
    """Calcula tudo: {'meses': [...], 'por_mes': {mes: calc}, 'franqueados': [...ordenados]}."""
    por_mes = {mes: calcular_mes(*dados[mes]) for mes in meses}
    nomes = sorted({u for calc in por_mes.values() for u in calc})

    def agregar(unidade, lista_meses):
        tb = sum(por_mes[m].get(unidade, {}).get('total_base', 0.0) for m in lista_meses)
        ta = sum(por_mes[m].get(unidade, {}).get('total_atual', 0.0) for m in lista_meses)
        pts = sum(por_mes[m].get(unidade, {}).get('pontos', 0) for m in lista_meses)
        return {'total_base': tb, 'total_atual': ta, 'pontos': pts,
                'var': (ta - tb) / tb if tb > 0 else None}

    franqueados = []
    for u in nomes:
        f = {'unidade': u, 'geral': agregar(u, meses), 'tri': {}}
        for chave, _, meses_tri in TRIMESTRES:
            presentes = [m for m in meses_tri if m in meses]
            if presentes:
                f['tri'][chave] = agregar(u, presentes)
        franqueados.append(f)

    franqueados.sort(key=lambda f: (-f['geral']['pontos'],
                                    -(f['geral']['var'] if f['geral']['var'] is not None else float('inf'))))
    return {'meses': meses, 'por_mes': por_mes, 'franqueados': franqueados}


# ---------------------------------------------------------------- painel público

def _pct(v, casas=1):
    return None if v is None else round(v * 100, casas)


def buscar_penalidades(url, ano):
    """Penalidades lançadas pelo time no acesso interno (/interno), via endpoint público
    (unidade = nome de exibição, mês, pontos). Falha de rede -> None (quem chama decide)."""
    import json, urllib.request
    try:
        with urllib.request.urlopen(f'{url}?ano={ano}', timeout=20) as r:
            dados = json.load(r)
        return [d for d in dados if isinstance(d, dict) and d.get('pontos')]
    except Exception as e:
        print(f'AVISO: não consegui ler as penalidades ({e})')
        return None


def _pen_por(penalidades, nome, meses_display=None):
    return sum(int(p['pontos']) for p in (penalidades or [])
               if p['unidade'] == nome and (meses_display is None or p['mes'] in meses_display))


def montar_dados_dashboard(ap, nome_exibicao, ano, ano_base, simulacao=False, penalidades=None):
    meses = ap['meses']
    ranking = []
    for f in ap['franqueados']:
        u = f['unidade']
        meses_info = []
        for mes in meses:
            c = ap['por_mes'][mes].get(u)
            if c is None:
                meses_info.append({'mes': MES_DISPLAY[mes], 'pontos': 0, 'varPct': None,
                                   'abaixoMeta': True, 'metaMinPct': 0, 'pontosPotencial': 0,
                                   'semDados': True, 'seguradoras': []})
                continue
            meses_info.append({
                'mes': MES_DISPLAY[mes],
                'pontos': int(c['pontos']),
                'pontosPotencial': int(c['pontos_potencial']),
                'varPct': _pct(c['var']),
                'abaixoMeta': bool(c['abaixo_meta']),
                'metaMinPct': round(min(c['total_atual'] / META_MINIMA, 1) * 100),
                'seguradoras': [{
                    'nome': s['seguradora'],
                    'serie': s['serie'],
                    'nova': s['nova'],
                    'varPct': None if s['nova'] else _pct(s['var']),
                    'semVendaBase': s['base'] <= 0,
                    # nova: % do mínimo de R$ 5 mil, limitado a 100% (acima disso revelaria o valor)
                    'atingPct': round(min(s['ating'], 1) * 100) if s['nova'] else round(s['ating'] * 100),
                    'pontos': int(s['pontos']),
                    'pontosPotencial': int(s['pontos_potencial']),
                } for s in c['seguradoras']],
            })
        tri = {k: {'pontos': int(v['pontos']), 'varPct': _pct(v['var'])} for k, v in f['tri'].items()}
        ranking.append({
            'nome': nome_exibicao(u),
            'pontos': int(f['geral']['pontos']),
            'varPct': _pct(f['geral']['var']),
            'tri': tri,
            'meses': meses_info,
        })

    trimestres = [{'key': k, 'label': lbl, 'meses': [MES_DISPLAY[m] for m in ms],
                   'temDados': any(m in meses for m in ms)} for k, lbl, ms in TRIMESTRES]
    return {
        'ano': ano, 'anoBase': ano_base, 'simulacao': simulacao,
        'meses': [MES_DISPLAY[m] for m in meses],
        'trimestres': trimestres,
        'metaMinima': META_MINIMA,
        'metaNova': META_MINIMA_SEGURADORA_NOVA,
        'ranking': ranking,
        'penalidades': penalidades or [],
    }


# ---------------------------------------------------------------- Excel interno (com R$)

def _cabecalho(ws, headers, larguras):
    ws.append(headers)
    for c in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=c)
        cell.fill, cell.font, cell.border = header_fill, header_font, border
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    for i, w in enumerate(larguras, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = 'A2'


def _formatar(ws, moeda=(), pct=(), centro=()):
    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.border = border
            if cell.column in moeda:
                cell.number_format = 'R$ #,##0.00'
            elif cell.column in pct:
                cell.number_format = '0.0%'
            if cell.column in centro:
                cell.alignment = Alignment(horizontal='center')


OURO_FILL = PatternFill(start_color='F1DFB2', end_color='F1DFB2', fill_type='solid')


def gerar_excel(ap, dados, out_path, ano, ano_base, penalidades=None, nome_exibicao=lambda u: u):
    """Ranking = Saldo (Pontos − Penalidades). Penalidades vêm do acesso interno, por nome de exibição."""
    aa, ab = str(ano)[-2:], str(ano_base)[-2:]
    pen = lambda u, meses_chave=None: _pen_por(
        penalidades, nome_exibicao(u), None if meses_chave is None else [MES_DISPLAY[m] for m in meses_chave])
    wb = Workbook()
    wb.remove(wb.active)

    def aba_ranking(titulo, chave_periodo, meses_chave):
        ws = wb.create_sheet(titulo)
        _cabecalho(ws, ['Posição', 'Unidade', f'Total {ano_base}', f'Total {ano}', 'Crescimento %', 'Pontos',
                        'Penalidades', 'Saldo'], [10, 32, 18, 18, 14, 10, 12, 10])
        linhas = []
        for f in ap['franqueados']:
            p = f['geral'] if chave_periodo == 'geral' else f['tri'].get(chave_periodo)
            if p is not None:
                pn = pen(f['unidade'], meses_chave)
                linhas.append((f['unidade'], p, pn, p['pontos'] - pn))
        # desempate (regulamento): % de crescimento geral ACUMULADO da campanha, em qualquer período
        linhas.sort(key=lambda x: (-x[3], -desempate[x[0]]))
        for i, (u, p, pn, saldo) in enumerate(linhas, 1):
            ws.append([f'{i}º', u, p['total_base'], p['total_atual'], p['var'], p['pontos'], -pn if pn else 0, saldo])
        _formatar(ws, moeda=(3, 4), pct=(5,), centro=(1, 6, 7, 8))

    desempate = {f['unidade']: (f['geral']['var'] if f['geral']['var'] is not None else float('inf'))
                 for f in ap['franqueados']}
    aba_ranking('Ranking Acumulado', 'geral', None)
    for chave, lbl, ms in TRIMESTRES:
        if any(m in ap['meses'] for m in ms):
            aba_ranking(f'Ranking {lbl}', chave, ms)

    for mes in ap['meses']:
        calc = ap['por_mes'][mes]
        sufixo = MES_DISPLAY[mes][:3]

        ws = wb.create_sheet(f'{sufixo}{aa} Resumo')
        _cabecalho(ws, ['Posição', 'Unidade', f'Total {sufixo}/{ab}', f'Total {sufixo}/{aa}', 'Crescimento %',
                        'Meta mínima R$ 30 mil', 'Pontos do mês', 'Penalidades', 'Saldo'],
                   [10, 32, 18, 18, 14, 16, 12, 12, 10])
        ordem = sorted(calc.items(), key=lambda kv: (-(kv[1]['pontos'] - pen(kv[0], [mes])),
                       -desempate.get(kv[0], float('inf'))))
        for i, (u, c) in enumerate(ordem, 1):
            pn = pen(u, [mes])
            ws.append([f'{i}º', u, c['total_base'], c['total_atual'], c['var'],
                       'Não atingiu' if c['abaixo_meta'] else 'Atingiu', c['pontos'], -pn if pn else 0, c['pontos'] - pn])
        _formatar(ws, moeda=(3, 4), pct=(5,), centro=(1, 6, 7, 8, 9))

        ws = wb.create_sheet(f'{sufixo}{aa} Seguradoras')
        _cabecalho(ws, ['Unidade', 'Seguradora', 'Série', f'Vendido {sufixo}/{ab}', f'Vendido {sufixo}/{aa}',
                        'Crescimento %', 'Atingimento %', 'Pontos da faixa', 'Multiplicador',
                        'Pontos', 'Observação'], [32, 20, 9, 16, 16, 13, 13, 11, 12, 9, 46])
        for u, c in sorted(calc.items()):
            for s in c['seguradoras']:
                obs = []
                if s['nova']:
                    obs.append(f"Venda em {sufixo}/{ab} abaixo de R$ 5.000 (ou sem venda): precisa de no mínimo R$ 5.000; atingindo, pontuação máxima")
                if c['abaixo_meta']:
                    obs.append('Unidade abaixo da meta mínima do mês (pontos zerados)')
                ws.append([u, s['seguradora'], s['serie'].capitalize(), s['base'], s['atual'], s['var'],
                           None if s['nova'] else s['ating'], s['pontos_faixa'], s['mult'], s['pontos'],
                           ' · '.join(obs)])
                if s['serie'] == 'ouro':
                    ws.cell(row=ws.max_row, column=3).fill = OURO_FILL
            ws.append([u, 'TOTAL DO MÊS', '', c['total_base'], c['total_atual'], c['var'], None, None, None,
                       c['pontos'], 'Atingiu a meta mínima' if not c['abaixo_meta'] else 'Não atingiu a meta mínima'])
            for col in range(1, 12):
                cell = ws.cell(row=ws.max_row, column=col)
                cell.font, cell.fill = Font(bold=True), total_fill
        _formatar(ws, moeda=(4, 5), pct=(6, 7), centro=(3, 8, 9, 10))
        ws.auto_filter.ref = f'A1:K{ws.max_row}'

    # bases brutas do ano corrente, para conferência
    for mes in ap['meses']:
        ws = wb.create_sheet(f'Base {MES_DISPLAY[mes][:3]}{aa}')
        _cabecalho(ws, ['Prêmio', 'Início de Vigência', 'Seguradora', 'Grupo', 'Série', 'Unidade', 'Ramo'],
                   [14, 18, 40, 16, 9, 34, 26])
        _, df_a = dados[mes]
        for _, r in df_a.iterrows():
            seg = r.get('SEGURADORA')
            g, serie = grupo_seguradora(seg)
            ws.append([r['PREMIO'], r['INICIO_VIGENCIA'], seg, g, serie.capitalize(), r['UNIDADE'], r['CELULA']])
    wb.save(out_path)
    return out_path
