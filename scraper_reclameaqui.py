"""
=============================================================================
 Livestrong Seguros — Inteligência de Mercado ReclameAqui
 Descrição: Varre segmentos do ReclameAqui, coleta métricas de empresas
             e injeta os dados em uma planilha do Google Sheets.
=============================================================================
"""

import time
import json
import re
import logging
from datetime import datetime
from typing import Optional

import gspread
from google.oauth2.service_account import Credentials
from playwright.sync_api import sync_playwright, Page, Response

# ---------------------------------------------------------------------------
# CONFIGURAÇÃO — edite apenas esta seção
# ---------------------------------------------------------------------------

# Caminho para o JSON de credenciais da Service Account do Google
CREDENTIALS_FILE = "C:\\Users\\MT\\Desktop\\metrics-livess\\credentials.json"

# ID da planilha do Google Sheets (parte da URL entre /d/ e /edit)
SPREADSHEET_ID = "1NWmTNY2EpVUH8f1RQVjUaUMMALA6MhrSaTec4Ig59Rc"

# Nome das abas (deve coincidir exatamente com o que está no Sheets)
ABA_DADOS       = "Dados ReclameAqui"
ABA_DASHBOARD   = "Dashboard"
ABA_CATEGORIAS  = "Categorias Alvo"

# Linha de cabeçalho na aba de dados
HEADER_ROW = [
    "Empresa",
    "URL da Empresa",
    "Categorias Onde Aparece",
    "Nota Geral",
    "Reclamações Respondidas",
    "Voltariam a Fazer Negócio",
    "Índice de Solução",
    "Nota do Consumidor",
    "Última Atualização",
]

# Empresa âncora (sempre ficará na 1ª linha de dados do Dashboard)
EMPRESA_ANCORA = "Livestrong Seguros"

# Delay entre requisições para não sobrecarregar o servidor (segundos)
DELAY_ENTRE_EMPRESAS = 2.5

# Lista negra de sub-links globais do ReclameAqui para evitar capturar lixo
LISTA_NEGRA = [
    "remessa-online", "nubank", "mercado-livre", "americanas", "magazine-luiza", 
    "shopee", "amazon", "claro", "vivo", "tim", "reclamar", "segmentos", 
    "compare", "noticias", "busca", "politica-de-privacidade", "termos-de-uso"
]

# ---------------------------------------------------------------------------
# LINKS DE SEGMENTOS (também serão gravados na aba "Categorias Alvo")
# ---------------------------------------------------------------------------

SEGMENTOS = {
    "Acidentes Pessoais":            "https://www.reclameaqui.com.br/segmentos/seguradoras/acidentes-pessoais/",
    "Clube de Benefícios e Vantagens": "https://www.reclameaqui.com.br/segmentos/seguradoras/clube-de-beneficios-e-vantagens/",
    "Corretora de Seguros":          "https://www.reclameaqui.com.br/segmentos/seguradoras/corretora-de-seguros/",
    "E-commerce Seguradoras":        "https://www.reclameaqui.com.br/segmentos/seguradoras/ecommerce-seguradoras/",
    "Insurtech":                     "https://www.reclameaqui.com.br/segmentos/seguradoras/insurtech/",
    "Seguradoras em Geral":          "https://www.reclameaqui.com.br/segmentos/seguradoras/seguradoras-em-geral/",
    "Seguro de Celular":             "https://www.reclameaqui.com.br/segmentos/seguradoras/seguro-de-celular/",
    "Seguro de Vida":                "https://www.reclameaqui.com.br/segmentos/seguradoras/seguro-de-vida/",
    "Seguro Residencial":            "https://www.reclameaqui.com.br/segmentos/seguradoras/seguro-residencial/",
    "Seguro Veicular":               "https://www.reclameaqui.com.br/segmentos/seguradoras/seguro-veicular/",
    "Seguro Saúde":                  "https://www.reclameaqui.com.br/segmentos/seguradoras/seguro-saude/",
    "Seguro Viagem":                 "https://www.reclameaqui.com.br/segmentos/seguradoras/seguro-viagem/",
}

# ---------------------------------------------------------------------------
# LOGGING
# ---------------------------------------------------------------------------

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    handlers=[
        logging.StreamHandler(),
        logging.FileHandler("scraper.log", encoding="utf-8"),
    ],
)
log = logging.getLogger(__name__)

_intercepted: dict = {}

def _on_response(response: Response) -> None:
    url = response.url
    if "/api/v3/company/" in url and response.status == 200:
        try:
            body = response.json()
            match = re.search(r"/company/([^/]+)/", url)
            if match:
                slug = match.group(1)
                _intercepted[slug] = body
        except Exception:
            pass


# ---------------------------------------------------------------------------
# SCRAPING — LISTAGEM DOS SEGMENTOS
# ---------------------------------------------------------------------------

def extrair_empresas_do_segmento(page: Page, url_segmento: str, nome_categoria: str) -> dict:
    empresas = {}
    log.info(f"Varrendo categoria: {nome_categoria}")

    try:
        # Corrigido para domcontentloaded para evitar timeouts com scripts pesados de terceiros
        page.goto(url_segmento, wait_until="domcontentloaded", timeout=30_000)
        page.wait_for_timeout(3000)  # Espera segura de hidratação visual

        html = page.content()
        
        # Estratégia Dupla: Captura via Regex direto nas aspas de links para garantir coleta
        slugs_encontrados = re.findall(r'href="[^"]*?\/empresa\/([a-zA-Z0-9-_]+)\/?"', html)
        
        for slug in slugs_encontrados:
            slug_clean = slug.lower()
            if slug_clean in LISTA_NEGRA or len(slug_clean) < 3:
                continue
                
            href = f"https://www.reclameaqui.com.br/empresa/{slug_clean}/"
            nome = slug_clean.replace("-", " ").title()

            if slug_clean not in empresas:
                empresas[slug_clean] = {"nome": nome, "url": href, "categorias": [nome_categoria]}
            else:
                if nome_categoria not in empresas[slug_clean]["categorias"]:
                    empresas[slug_clean]["categorias"].append(nome_categoria)

        log.info(f"  → {len(empresas)} empresas encontradas em '{nome_categoria}'")

    except Exception as e:
        log.error(f"  Erro ao varrer {url_segmento}: {e}")

    return empresas


# ---------------------------------------------------------------------------
# SCRAPING — MÉTRICAS DE CADA EMPRESA
# ---------------------------------------------------------------------------

def extrair_metricas_empresa(page: Page, slug: str, url_empresa: str) -> dict:
    metricas = {
        "nota_geral":            None,
        "respondidas":           None,
        "voltariam":             None,
        "indice_solucao":        None,
        "nota_consumidor":       None,
    }

    log.info(f"  Coletando métricas: {slug}")
    _intercepted.pop(slug, None)

    try:
        page.goto(url_empresa, wait_until="domcontentloaded", timeout=30_000)
        page.wait_for_timeout(2000)

        dados_api = _intercepted.get(slug)
        if dados_api:
            metricas = _parse_api_json(dados_api)
            return metricas

        metricas = _parse_html(page)

    except Exception as e:
        log.error(f"  Erro ao coletar métricas de {slug}: {e}")

    return metricas


def _parse_api_json(dados: dict) -> dict:
    metricas = {}
    metricas["nota_geral"] = _safe_float(dados.get("score") or dados.get("nota") or dados.get("raiScore"))
    metricas["respondidas"] = _percent_to_float(dados.get("answeredPercentage") or dados.get("respondidas"))
    metricas["voltariam"] = _percent_to_float(dados.get("againPercentage") or dados.get("voltariam"))
    metricas["indice_solucao"] = _percent_to_float(dados.get("solutionIndex") or dados.get("indiceSolucao"))
    metricas["nota_consumidor"] = _safe_float(dados.get("consumerScore") or dados.get("notaConsumidor"))
    return metricas


def _parse_html(page: Page) -> dict:
    metricas = {
        "nota_geral":      None,
        "respondidas":     None,
        "voltariam":       None,
        "indice_solucao":  None,
        "nota_consumidor": None,
    }
    try:
        nota_el = page.query_selector("[data-testid='company-score'], .score-value, .company-score")
        if nota_el:
            metricas["nota_geral"] = _safe_float(nota_el.inner_text())

        html_src = page.content()
        nota_geral_regex = re.search(r'"score":\s*([0-9.]+)', html_src)
        if nota_geral_regex and not metricas["nota_geral"]:
            metricas["nota_geral"] = float(nota_geral_regex.group(1))

        stats_els = page.query_selector_all(".company-stats .stat-item, [data-testid*='stat']")
        for el in stats_els:
            texto = (el.inner_text() or "").lower()
            valor_match = re.search(r"(\d+(?:[.,]\d+)?)\s*%", texto)
            if not valor_match:
                continue
            valor = _percent_to_float(valor_match.group(1))

            if "respond" in texto:
                metricas["respondidas"] = valor
            elif "cura" in texto or "volta" in texto or "negócio" in texto:
                metricas["voltariam"] = valor
            elif "soluc" in texto or "solução" in texto:
                metricas["indice_solucao"] = valor

        consumidor_el = page.query_selector("[data-testid='consumer-score'], .consumer-score")
        if consumidor_el:
            metricas["nota_consumidor"] = _safe_float(consumidor_el.inner_text())
    except Exception as e:
        log.warning(f"    Erro no parse HTML: {e}")
    return metricas


def _safe_float(value) -> Optional[float]:
    if value is None:
        return None
    try:
        cleaned = str(value).replace(",", ".").replace("%", "").strip()
        return float(cleaned)
    except (ValueError, TypeError):
        return None


def _percent_to_float(value) -> Optional[float]:
    f = _safe_float(value)
    if f is None:
        return None
    return f / 100.0 if f > 1.5 else f


# ---------------------------------------------------------------------------
# GOOGLE SHEETS (Modificado com nomeação explicita de argumentos gspread v6)
# ---------------------------------------------------------------------------

def conectar_sheets() -> gspread.Spreadsheet:
    escopos = [
        "https://spreadsheets.google.com/feeds",
        "https://www.googleapis.com/auth/spreadsheets",
        "https://www.googleapis.com/auth/drive",
    ]
    creds = Credentials.from_service_account_file(CREDENTIALS_FILE, scopes=escopos)
    client = gspread.authorize(creds)
    planilha = client.open_by_key(SPREADSHEET_ID)
    log.info("Conectado ao Google Sheets com sucesso.")
    return planilha


def garantir_abas(planilha: gspread.Spreadsheet) -> None:
    nomes_existentes = [ws.title for ws in planilha.worksheets()]
    for aba in [ABA_DADOS, ABA_DASHBOARD, ABA_CATEGORIAS]:
        if aba not in nomes_existentes:
            planilha.add_worksheet(title=aba, rows=500, cols=20)
            log.info(f"Aba criada: '{aba}'")


def atualizar_aba_categorias(planilha: gspread.Spreadsheet) -> None:
    ws = planilha.worksheet(ABA_CATEGORIAS)
    ws.clear()
    # Atualizado para padrão gspread v6 nomeado
    ws.update(range_name="A1", values=[["Categoria", "URL do Segmento"]])
    ws.update(range_name="A2", values=[[nome, url] for nome, url in SEGMENTOS.items()])
    ws.format("A1:B1", {"textFormat": {"bold": True}})
    log.info("Aba 'Categorias Alvo' updated.")


def gravar_dados(planilha: gspread.Spreadsheet, empresas: dict) -> None:
    ws = planilha.worksheet(ABA_DADOS)
    ws.clear()

    agora = datetime.now().strftime("%d/%m/%Y %H:%M")
    linhas = [HEADER_ROW]

    for slug, dados in empresas.items():
        m = dados.get("metricas", {})
        categorias_str = "; ".join(dados.get("categorias", []))

        linha = [
            dados.get("nome", slug),
            dados.get("url", ""),
            categorias_str,
            m.get("nota_geral"),
            m.get("respondidas"),
            m.get("voltariam"),
            m.get("indice_solucao"),
            m.get("nota_consumidor"),
            agora,
        ]
        linhas.append(linha)

    linhas_limpas = [
        [("" if v is None else v) for v in linha]
        for linha in linhas
    ]

    # Atualizado para padrão gspread v6 nomeado
    ws.update(range_name="A1", values=linhas_limpas, value_input_option="USER_ENTERED")

    ws.format("A1:I1", {
        "textFormat": {"bold": True},
        "backgroundColor": {"red": 0.12, "green": 0.56, "blue": 1.0},
    })

    num_linhas = len(linhas_limpas)
    if num_linhas > 1:
        ws.format(f"E2:G{num_linhas}", {"numberFormat": {"type": "PERCENT", "pattern": "0.0%"}})

    log.info(f"Aba '{ABA_DADOS}' atualizada com {len(linhas_limpas) - 1} empresas.")


def configurando_dashboard(planilha: gspread.Spreadsheet, empresas: dict) -> None:
    ws = planilha.worksheet(ABA_DASHBOARD)
    ws.clear()

    num_empresas = len(empresas) + 1

    # Atualizado para padrão gspread v6 nomeado
    ws.update(range_name="A1", values=[["🏆 Dashboard — Inteligência de Mercado ReclameAqui"]])
    ws.format("A1", {"textFormat": {"bold": True, "fontSize": 14}})
    ws.update(range_name="A2", values=[["Atualizado em: " + datetime.now().strftime('%d/%m/%Y %H:%M')]])

    header = ["Empresa", "Nota Geral", "Resp. Respondidas", "Voltariam", "Índice Solução", "Nota Consumidor", "Categorias"]
    ws.update(range_name="A4", values=[header])
    ws.format("A4:G4", {"textFormat": {"bold": True}})

    ws.update(range_name="A5", values=[[EMPRESA_ANCORA]])
    ws.format("A5", {"textFormat": {"bold": True, "foregroundColor": {"red": 0.0, "green": 0.5, "blue": 0.0}}})

    for col_idx, col_dados in enumerate([4, 5, 6, 7, 8], start=2):
        col_letra = chr(64 + col_idx)
        formula = f'=IFERROR(VLOOKUP("{EMPRESA_ANCORA}",\'{ABA_DADOS}\'!A:I,{col_dados},0),"—")'
        ws.update(range_name=f"{col_letra}5", values=[[formula]], value_input_option="USER_ENTERED")

    ws.update(range_name="G5", values=[[f'=IFERROR(VLOOKUP("{EMPRESA_ANCORA}",\'{ABA_DADOS}\'!A:I,3,0),"—")']], value_input_option="USER_ENTERED")

    formula_array = (
        f"=IFERROR(SORT(FILTER("
        f"CHOOSE({{1,2,3,4,5,6,7}},'{ABA_DADOS}'!A2:A,'{ABA_DADOS}'!D2:D,"
        f"'{ABA_DADOS}'!E2:E,'{ABA_DADOS}'!F2:F,'{ABA_DADOS}'!G2:G,"
        f"'{ABA_DADOS}'!H2:H,'{ABA_DADOS}'!C2:C),"
        f"'{ABA_DADOS}'!A2:A<>\"{EMPRESA_ANCORA}\","
        f"'{ABA_DADOS}'!D2:D<>\"\"),2,FALSE),)"
    )
    ws.update(range_name="A6", values=[[formula_array]], value_input_option="USER_ENTERED")
    ws.format(f"C5:E{num_empresas + 50}", {"numberFormat": {"type": "PERCENT", "pattern": "0.0%"}})

    ws.update(
        range_name=f"A{num_empresas + 15}",
        values=[["ℹ️ GRÁFICOS: Selecione B4:B (Nota Geral) + A4:A (Empresa) → Inserir → Gráfico de barras."]]
    )
    log.info("Aba 'Dashboard' configurada.")


# ---------------------------------------------------------------------------
# FLUXO PRINCIPAL
# ---------------------------------------------------------------------------

def main():
    log.info("=" * 60)
    log.info(" Iniciando Coleta Segura — Livestrong Seguros")
    log.info("=" * 60)

    todas_empresas: dict = {}

    with sync_playwright() as pw:
        browser = pw.chromium.launch(
            headless=True,
            args=[
                "--no-sandbox",
                "--disable-setuid-sandbox",
                "--disable-blink-features=AutomationControlled",
                "--disable-dev-shm-usage",
                "--window-size=1920,1080",
            ],
        )

        context = browser.new_context(
            user_agent="Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36",
            viewport={"width": 1920, "height": 1080},
            locale="pt-BR",
            timezone_id="America/Sao_Paulo",
        )

        context.add_init_script("Object.defineProperty(navigator, 'webdriver', {get: () => undefined})")
        page = context.new_page()
        page.on("response", _on_response)

        log.info("\n── FASE 1: Listagem dos segmentos ──")
        for nome_cat, url_cat in SEGMENTOS.items():
            empresas_cat = extrair_empresas_do_segmento(page, url_cat, nome_cat)
            for slug, info in empresas_cat.items():
                if slug not in todas_empresas:
                    todas_empresas[slug] = info
                else:
                    for cat in info["categorias"]:
                        if cat not in todas_empresas[slug]["categorias"]:
                            todas_empresas[slug]["categorias"].append(cat)

        log.info(f"\nTotal de empresas únicas encontradas: {len(todas_empresas)}")

        if len(todas_empresas) > 0:
            log.info("\n── FASE 2: Coleta de métricas individuais ──")
            for i, (slug, dados) in enumerate(todas_empresas.items(), start=1):
                log.info(f"[{i}/{len(todas_empresas)}] {dados['nome']}")
                metricas = extrair_metricas_empresa(page, slug, dados["url"])
                todas_empresas[slug]["metricas"] = metricas
        else:
            log.warning("Nenhuma empresa coletada nas listagens para extrair métricas.")

        browser.close()

    log.info("\n── FASE 3: Atualizando Google Sheets ──")
    planilha = conectar_sheets()
    garantir_abas(planilha)
    atualizar_aba_categorias(planilha)
    gravar_dados(planilha, todas_empresas)
    configurando_dashboard(planilha, todas_empresas)

    log.info("\n✅ Processo concluído com sucesso!")

if __name__ == "__main__":
    main()