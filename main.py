"""
Rotina diária da campanha "Arrancada de Vendas", rodando na nuvem (Render Cron Job) —
não depende do Mac do usuário estar ligado.

1. Baixa os arquivos-fonte (pastas 25/ e 26/) do Google Drive via conta de serviço.
2. Processa tudo com a MESMA lógica de negócio do pipeline local (montar_comparativo.py).
3. Sobe a planilha consolidada de volta pro Drive.
4. Gera o dashboard e publica no Vercel (link público).
"""
import json
import math
import os
import re
import shutil
import subprocess
import sys
import tempfile

# IMPORTANTE: PASTA_ARRANCADA_BASE precisa estar definida ANTES de importar
# montar_comparativo, porque ele lê essa env var só uma vez, na hora do import.
TMP_ROOT = tempfile.mkdtemp(prefix='campanha_')
os.environ['PASTA_ARRANCADA_BASE'] = TMP_ROOT

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import drive_sync
import campanha_2027
from montar_comparativo import (carregar_tudo, gerar_excel, MES_DISPLAY, META_MINIMA, EXCEL_BACKUPS_DIR,
                                PASTA_26, ARQUIVO_BACKUP_26)

SCRATCH = os.path.dirname(os.path.abspath(__file__))
DEPLOY_DIR = os.path.join(TMP_ROOT, 'deploy')
DEPLOY_INDEX = os.path.join(DEPLOY_DIR, 'index.html')
REGULAMENTO_NOME_DRIVE = 'Arrancada_de_Vendas (1) 2.pdf'
REGULAMENTO_DEPLOY_NAME = 'regulamento-campanha.pdf'
EXCEL_NOME = 'Comparativo_Campanha_Jan25_vs_Jan26.xlsx'
TEMPLATE_PATH = os.path.join(SCRATCH, 'dashboard_template.html')
LOGO_LIGHT_B64_PATH = os.path.join(SCRATCH, 'logo_black_gold_b64.txt')
LOGO_DARK_B64_PATH = os.path.join(SCRATCH, 'logo_gold_b64.txt')
VERCEL_PROJECT_JSON = os.path.join(SCRATCH, 'vercel_project.json')

# ---- Campanha 2027 (regras novas: seguradoras ouro/prata, trimestres) ----
TEMPLATE_2027_PATH = os.path.join(SCRATCH, 'dashboard_template_2027.html')
EXCEL_2027_NOME = 'Comparativo_Campanha_2027.xlsx'
REGULAMENTO_2027_DEPLOY_NAME = 'regulamento-campanha-2027.pdf'
# API de penalidades + página interna (/interno.html), copiadas em TODO deploy (senão o
# deploy diário apagaria as funções). Penalidades ficam no Postgres piaseg-leads-db.
SITE_DIR = os.path.join(SCRATCH, 'site')
PENALIDADES_URL = 'https://piaseg-campanha-dashboard.vercel.app/api/penalidades'
# Enquanto não houver venda de 2027, o link público fica EXATAMENTE como sempre foi
# (só o painel 2025/2026, sem abas). Com dados de 2027, entram as abas e a página
# inicial passa a ser a de 2027; a de 2026 continua em /2026.html.
# MOSTRAR_ABA_2027=1 força as abas antes disso (ex: para divulgar as regras).
ABAS = [('2026', 'Campanha 2025/2026'), ('2027', 'Campanha 2026/2027')]

CONECTIVOS = {'da', 'de', 'do', 'das', 'dos', 'e'}


def pd_isna(v):
    try:
        return v is None or math.isnan(v)
    except Exception:
        return False


def nome_exibicao(nome):
    partes = nome.split()
    out = []
    for i, p in enumerate(partes):
        pl = p.lower()
        out.append(pl if (i > 0 and pl in CONECTIVOS) else pl.capitalize())
    return ' '.join(out)


def montar_dados_dashboard(meses_comuns, comps_mensais, comp_geral):
    por_unidade_mes = {}
    for mes in meses_comuns:
        comp = comps_mensais[mes]
        for _, row in comp.iterrows():
            nome = row['UNIDADE_CURTA']
            por_unidade_mes.setdefault(nome, {})[mes] = {
                'pontos': int(row['PONTOS']),
                'varPct': None if pd_isna(row['VAR_%']) else round(float(row['VAR_%']) * 100, 1),
                'abaixoMeta': bool(row['TOTAL_26'] < META_MINIMA),
            }

    ranking = []
    for _, row in comp_geral.iterrows():
        nome = row['UNIDADE_CURTA']
        meses_info = []
        for mes in meses_comuns:
            info = por_unidade_mes.get(nome, {}).get(mes, {'pontos': 0, 'varPct': None, 'abaixoMeta': True})
            meses_info.append({
                'mes': MES_DISPLAY[mes],
                'pontos': info['pontos'],
                'varPct': info['varPct'],
                'abaixoMeta': info['abaixoMeta'],
            })
        var_pct = row['VAR_%']
        ranking.append({
            'nome': nome_exibicao(nome),
            'varPct': None if pd_isna(var_pct) else round(float(var_pct) * 100, 1),
            'pontos': int(row['PONTOS']),
            'todosAbaixoMeta': all(m['abaixoMeta'] for m in meses_info),
            'meses': meses_info,
        })

    for i, r in enumerate(ranking):
        r['posicao'] = i + 1

    return {
        'meses': [MES_DISPLAY[m] for m in meses_comuns],
        'metaMinima': META_MINIMA,
        'ranking': ranking,
    }


def gerar_dashboard_html(dados):
    with open(TEMPLATE_PATH, encoding='utf-8') as f:
        template = f.read()
    with open(LOGO_LIGHT_B64_PATH, encoding='utf-8') as f:
        logo_light_b64 = f.read().strip()
    with open(LOGO_DARK_B64_PATH, encoding='utf-8') as f:
        logo_dark_b64 = f.read().strip()
    payload = json.dumps(dados, ensure_ascii=False)
    html = (template
            .replace('__DATA_JSON__', payload)
            .replace('__LOGO_LIGHT_B64__', logo_light_b64)
            .replace('__LOGO_DARK_B64__', logo_dark_b64))
    return html


def gerar_dashboard_2027_html(dados):
    """Fragmento do painel 2027. O CSS-base vem do template de 2026 (mesma identidade visual,
    sem duplicar estilo); o template 2026 em si não é alterado."""
    with open(TEMPLATE_PATH, encoding='utf-8') as f:
        base_css = re.search(r'<style>(.*?)</style>', f.read(), re.S).group(1)
    with open(TEMPLATE_2027_PATH, encoding='utf-8') as f:
        template = f.read()
    with open(LOGO_LIGHT_B64_PATH, encoding='utf-8') as f:
        logo_light_b64 = f.read().strip()
    with open(LOGO_DARK_B64_PATH, encoding='utf-8') as f:
        logo_dark_b64 = f.read().strip()
    payload = json.dumps(dados, ensure_ascii=False).replace('</', '<\\/')
    return (template
            .replace('/*__BASE_CSS__*/', base_css)
            .replace('__ANO_BASE__', str(dados['anoBase']))
            .replace('__ANO__', str(dados['ano']))
            .replace('__DATA_JSON__', payload)
            .replace('__LOGO_LIGHT_B64__', logo_light_b64)
            .replace('__LOGO_DARK_B64__', logo_dark_b64))


def injetar_abas(fragmento, ativa):
    """Coloca a barra de abas (2025/2026 | 2026/2027) no topo da página, sem mexer no resto."""
    ativo_attr = ' class="is-active" aria-current="page"'
    links = ''.join(
        '<a href="%s.html"%s>%s</a>' % (chave, ativo_attr if chave == ativa else '', rotulo)
        for chave, rotulo in ABAS)
    barra = ('<style>.year-tabs{display:flex;gap:6px;flex-wrap:wrap;padding:20px 0 0}'
             '.year-tabs a{font-size:13px;font-weight:600;text-decoration:none;padding:7px 14px;border-radius:100px;'
             'border:1px solid var(--border);color:var(--ink-secondary);background:var(--surface-card)}'
             '.year-tabs a:hover{border-color:var(--accent);color:var(--ink-primary)}'
             '.year-tabs a.is-active{background:var(--ink-primary);border-color:var(--ink-primary);color:var(--surface-page)}'
             '.year-tabs + .hero{padding-top:32px}</style>'
             f'<nav class="year-tabs" aria-label="Escolher campanha">{links}</nav>')
    marcador = '<div class="page">'
    assert marcador in fragmento, 'template sem <div class="page">'
    return fragmento.replace(marcador, marcador + '\n' + barra, 1)


def processar_2027(service, raiz_id, regulamento_2027_local):
    """Apura a campanha 2027 (pasta 27/ vs. 26/). Retorna o dicionário do painel ou None
    se ainda não houver nenhum arquivo de 2027."""
    meses, dados = campanha_2027.carregar(PASTA_26, ARQUIVO_BACKUP_26,
                                          campanha_2027.PASTA_27, campanha_2027.ARQUIVO_BACKUP_27)
    if not meses:
        return None
    ap = campanha_2027.apurar(meses, dados)
    penalidades = campanha_2027.buscar_penalidades(PENALIDADES_URL, 2027)
    excel = os.path.join(TMP_ROOT, EXCEL_2027_NOME)
    campanha_2027.gerar_excel(ap, dados, excel, 2027, 2026, penalidades, nome_exibicao)
    try:
        drive_sync.enviar_arquivo(service, raiz_id, EXCEL_2027_NOME, excel,
                                  mime_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
    except Exception as e:
        # A conta de serviço não consegue CRIAR arquivo novo no Drive (só atualizar). O arquivo
        # Comparativo_Campanha_2027.xlsx já foi criado uma vez manualmente; se sumir, recriar.
        print(f'AVISO: não consegui enviar {EXCEL_2027_NOME} pro Drive — {e}', file=sys.stderr)
    dados_painel = campanha_2027.montar_dados_dashboard(ap, nome_exibicao, 2027, 2026, penalidades=penalidades)
    dados_painel['regulamentoUrl'] = REGULAMENTO_2027_DEPLOY_NAME if regulamento_2027_local else None
    return dados_painel


def achar_regulamento_2027(service, raiz_id):
    """Regulamento 2027 = o PDF MAIS RECENTE com '2027' no nome, na pasta "Arrancada de Vendas"
    ou em qualquer pasta compartilhada com a conta de serviço (ex.: a pasta do Marketing
    "Campanha de Vendas/2027", se for compartilhada) — assim uma versão nova do PDF entra sozinha."""
    candidatos = [i for i in drive_sync.listar_arquivos(service, raiz_id)
                  if i['name'].lower().endswith('.pdf') and '2027' in i['name']]
    try:
        resp = service.files().list(
            q="name contains '2027' and mimeType = 'application/pdf' and trashed = false",
            fields='files(id, name, mimeType, modifiedTime)', pageSize=20,
            supportsAllDrives=True, includeItemsFromAllDrives=True).execute()
        candidatos += resp.get('files', [])
    except Exception as e:
        print(f'AVISO: busca ampla do regulamento 2027 falhou ({e})', file=sys.stderr)
    if not candidatos:
        return None
    return max(candidatos, key=lambda i: i.get('modifiedTime', ''))


def gerar_html_standalone(fragmento, out_path):
    titulo_m = re.search(r'<title>.*?</title>', fragmento, re.S)
    style_m = re.search(r'<style>.*?</style>', fragmento, re.S)
    resto = fragmento
    if titulo_m:
        resto = resto.replace(titulo_m.group(0), '')
    if style_m:
        resto = resto.replace(style_m.group(0), '')
    head = (titulo_m.group(0) if titulo_m else '') + '\n' + (style_m.group(0) if style_m else '')
    doc = f"""<!DOCTYPE html>
<html lang="pt-BR">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
{head}
</head>
<body>
{resto}
</body>
</html>
"""
    os.makedirs(os.path.dirname(out_path), exist_ok=True)
    with open(out_path, 'w', encoding='utf-8') as f:
        f.write(doc)
    return out_path


def _deploy_de_producao_recente(token, project_id, team_id, desde_ms):
    """Consulta a API do Vercel por um deployment de produção pronto (READY) criado
    depois de `desde_ms` — usado como checagem independente do código de saída do
    `npx vercel`, porque esse CLI já relatou falha (returncode != 0) em runs que na
    verdade publicaram com sucesso (ex: instabilidade de rede no fim do comando, depois
    do deploy já ter sido criado e promovido). Sem essa checagem, o script gravava um
    alarme falso de erro mesmo quando o link público já estava atualizado."""
    import urllib.request
    url = (f'https://api.vercel.com/v6/deployments?projectId={project_id}'
           f'&teamId={team_id}&target=production&limit=5')
    req = urllib.request.Request(url, headers={'Authorization': f'Bearer {token}'})
    with urllib.request.urlopen(req, timeout=20) as resp:
        data = json.load(resp)
    for d in data.get('deployments', []):
        if d.get('createdAt', 0) >= desde_ms and d.get('readyState') == 'READY':
            return d
    return None


def publicar_vercel():
    os.makedirs(os.path.join(DEPLOY_DIR, '.vercel'), exist_ok=True)
    shutil.copyfile(VERCEL_PROJECT_JSON, os.path.join(DEPLOY_DIR, '.vercel', 'project.json'))

    token = os.environ.get('VERCEL_TOKEN')
    if not token:
        raise RuntimeError('VERCEL_TOKEN não está definida.')

    with open(VERCEL_PROJECT_JSON) as f:
        proj = json.load(f)

    import time
    for tentativa in (1, 2):
        desde_ms = int(time.time() * 1000)
        resultado = subprocess.run(
            ['npx', 'vercel', '--prod', '--yes', '--token', token,
             '--scope', 'silvanopiacentine1-9451s-projects'],
            cwd=DEPLOY_DIR, capture_output=True, text=True,
        )
        print(resultado.stdout)
        print(resultado.stderr, file=sys.stderr)
        if resultado.returncode == 0:
            return
        # O CLI relatou falha, mas confirma pela API antes de desistir — já aconteceu de
        # o deploy ser criado e promovido com sucesso mesmo com o CLI retornando erro.
        try:
            deploy = _deploy_de_producao_recente(token, proj['projectId'], proj['orgId'], desde_ms)
        except Exception as e_check:
            deploy = None
            print(f'(checagem via API do Vercel falhou: {e_check})', file=sys.stderr)
        if deploy:
            print(f"AVISO: CLI retornou erro na tentativa {tentativa}, mas a API confirma "
                  f"deploy pronto em produção ({deploy.get('url')}) — considerando sucesso.")
            return
        print(f"AVISO: tentativa {tentativa} de publicação falhou.")
        if tentativa == 1:
            time.sleep(15)
    raise RuntimeError('Publicação no Vercel falhou (2 tentativas, confirmado via API).')


def checkpoint(service, raiz_id, texto):
    """Grava um marcador de progresso em ultimo_erro_render.txt (update, não create —
    o arquivo já existe, criado manualmente uma vez). Serve de diagnóstico remoto: se o
    processo for morto abruptamente (ex: falta de memória) e nunca chegar no except do
    final, o último checkpoint gravado mostra exatamente até onde ele conseguiu ir."""
    try:
        caminho = os.path.join(TMP_ROOT, 'checkpoint.txt')
        import datetime
        with open(caminho, 'w') as f:
            f.write(f"[{datetime.datetime.utcnow().isoformat()}] {texto}\n")
        drive_sync.enviar_arquivo(service, raiz_id, 'ultimo_erro_render.txt', caminho, mime_type='text/plain')
    except Exception as e2:
        print(f'(checkpoint falhou: {e2})', file=sys.stderr)


def main():
    service = drive_sync.get_service()
    raiz_id = drive_sync.find_root_folder(service, 'Arrancada de Vendas')
    checkpoint(service, raiz_id, 'autenticado, achou a pasta raiz')

    pasta_25 = drive_sync.find_child(service, raiz_id, '25', drive_sync.FOLDER_MIME)
    pasta_26 = drive_sync.find_child(service, raiz_id, '26', drive_sync.FOLDER_MIME)
    if not pasta_25 or not pasta_26:
        raise RuntimeError('Subpastas "25" e/ou "26" não encontradas dentro de "Arrancada de Vendas".')

    print('Baixando arquivos-fonte do Drive...')
    drive_sync.baixar_pasta(service, pasta_25['id'], os.path.join(TMP_ROOT, '25'))
    checkpoint(service, raiz_id, 'baixou pasta 25')
    drive_sync.baixar_pasta(service, pasta_26['id'], os.path.join(TMP_ROOT, '26'))
    checkpoint(service, raiz_id, 'baixou pasta 26')

    # Campanha 2027: a pasta 27/ é opcional (só existe/tem arquivo a partir de jan/2027).
    pasta_27 = drive_sync.find_child(service, raiz_id, '27', drive_sync.FOLDER_MIME)
    if pasta_27:
        drive_sync.baixar_pasta(service, pasta_27['id'], os.path.join(TMP_ROOT, '27'))
        checkpoint(service, raiz_id, 'baixou pasta 27')
    regulamento_2027_local = None
    reg27 = achar_regulamento_2027(service, raiz_id)
    if reg27:
        regulamento_2027_local = os.path.join(TMP_ROOT, 'regulamento_2027.pdf')
        drive_sync.baixar_arquivo(service, reg27['id'], reg27['mimeType'], regulamento_2027_local)

    regulamento_item = drive_sync.find_child(service, raiz_id, REGULAMENTO_NOME_DRIVE)
    regulamento_local = None
    if regulamento_item:
        regulamento_local = os.path.join(TMP_ROOT, REGULAMENTO_NOME_DRIVE)
        drive_sync.baixar_arquivo(service, regulamento_item['id'], regulamento_item['mimeType'], regulamento_local)
    checkpoint(service, raiz_id, 'baixou regulamento (ou não achou)')

    meses_comuns, dados_mes, comps_mensais, comp_geral = carregar_tudo()
    checkpoint(service, raiz_id, f'carregar_tudo OK, meses={meses_comuns}')

    # Baixa a versão anterior do Excel (se existir) ANTES de gerar a nova — gerar_excel()
    # compara contra ela pra avisar se a atualização nova tem menos meses que a última
    # (ver "Proteção contra perda de dados" na memória do projeto). Sem isso, rodando
    # num container efêmero, essa checagem nunca teria nada pra comparar.
    excel_local = os.path.join(TMP_ROOT, EXCEL_NOME)
    excel_anterior_item = drive_sync.find_child(service, raiz_id, EXCEL_NOME)
    if excel_anterior_item:
        drive_sync.baixar_arquivo(service, excel_anterior_item['id'], excel_anterior_item['mimeType'], excel_local)

    gerar_excel(meses_comuns, dados_mes, comps_mensais, comp_geral, excel_local)
    checkpoint(service, raiz_id, 'gerar_excel OK')
    print('Planilha gerada, enviando de volta pro Drive...')
    drive_sync.enviar_arquivo(
        service, raiz_id, EXCEL_NOME, excel_local,
        mime_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    )
    checkpoint(service, raiz_id, 'excel enviado pro Drive')

    # NÃO sobe o backup timestampado pro Drive: contas de serviço do Google não têm cota
    # de armazenamento própria pra CRIAR arquivos novos numa pasta pessoal comum (só
    # conseguem ATUALIZAR o que já existe) — toda tentativa de criar um arquivo novo
    # (nome com timestamp, sempre diferente) falha com 403 "storageQuotaExceeded".
    # Testado em 2026-10-02. O backup fica só local, no container efêmero, e é perdido
    # no fim da rodada — aceito por ora (ver memória do projeto pra como resolver
    # de verdade, se um dia for importante: mover a pasta pra um Shared Drive).

    os.makedirs(DEPLOY_DIR, exist_ok=True)
    shutil.copytree(SITE_DIR, DEPLOY_DIR, dirs_exist_ok=True)
    if regulamento_local:
        shutil.copyfile(regulamento_local, os.path.join(DEPLOY_DIR, REGULAMENTO_DEPLOY_NAME))

    dados_dashboard = montar_dados_dashboard(meses_comuns, comps_mensais, comp_geral)
    dados_dashboard['regulamentoUrl'] = REGULAMENTO_DEPLOY_NAME if regulamento_local else None
    fragmento = gerar_dashboard_html(dados_dashboard)

    dados_2027 = processar_2027(service, raiz_id, regulamento_2027_local)
    checkpoint(service, raiz_id, f"campanha 2027: {'meses=' + str(dados_2027['meses']) if dados_2027 else 'sem dados ainda'}")
    if dados_2027 is None and os.environ.get('MOSTRAR_ABA_2027') == '1':
        dados_2027 = campanha_2027.montar_dados_dashboard(
            {'meses': [], 'por_mes': {}, 'franqueados': []}, nome_exibicao, 2027, 2026)
        dados_2027['regulamentoUrl'] = REGULAMENTO_2027_DEPLOY_NAME if regulamento_2027_local else None

    if dados_2027 is None:
        # Sem 2027: página única, idêntica ao que sempre foi publicado.
        gerar_html_standalone(fragmento, DEPLOY_INDEX)
    else:
        if regulamento_2027_local:
            shutil.copyfile(regulamento_2027_local, os.path.join(DEPLOY_DIR, REGULAMENTO_2027_DEPLOY_NAME))
        pagina_2026 = injetar_abas(fragmento, '2026')
        pagina_2027 = injetar_abas(gerar_dashboard_2027_html(dados_2027), '2027')
        gerar_html_standalone(pagina_2026, os.path.join(DEPLOY_DIR, '2026.html'))
        gerar_html_standalone(pagina_2027, os.path.join(DEPLOY_DIR, '2027.html'))
        inicial = pagina_2027 if dados_2027['meses'] else pagina_2026
        gerar_html_standalone(inicial, DEPLOY_INDEX)
    # lista de unidades para o acesso interno (nome igual ao do ranking)
    nomes = [r['nome'] for r in (dados_2027['ranking'] if dados_2027 and dados_2027['ranking'] else dados_dashboard['ranking'])]
    with open(os.path.join(DEPLOY_DIR, 'unidades.json'), 'w', encoding='utf-8') as f:
        json.dump(sorted(nomes), f, ensure_ascii=False)
    checkpoint(service, raiz_id, 'dashboard html gerado, indo pro vercel')

    print('Publicando no Vercel...')
    publicar_vercel()
    checkpoint(service, raiz_id, 'publicou no vercel - FIM OK')

    print('Meses processados:', [MES_DISPLAY[m] for m in meses_comuns])
    print('Concluído com sucesso.')


def registrar_erro_no_drive(texto):
    """Grava o traceback num arquivo já existente no Drive (update, não create — conta de
    serviço não tem cota pra criar arquivo novo). Só pra depuração remota; nunca deixa um
    problema aqui derrubar o motivo real do erro."""
    try:
        service = drive_sync.get_service()
        raiz_id = drive_sync.find_root_folder(service, 'Arrancada de Vendas')
        caminho = os.path.join(TMP_ROOT, 'erro.txt')
        with open(caminho, 'w') as f:
            f.write(texto)
        drive_sync.enviar_arquivo(service, raiz_id, 'ultimo_erro_render.txt', caminho, mime_type='text/plain')
    except Exception as e2:
        print(f'(não consegui registrar o erro no Drive: {e2})', file=sys.stderr)


if __name__ == '__main__':
    try:
        main()
    except Exception:
        import traceback
        tb = traceback.format_exc()
        print(tb, file=sys.stderr)
        registrar_erro_no_drive(tb)
        raise
    finally:
        shutil.rmtree(TMP_ROOT, ignore_errors=True)
