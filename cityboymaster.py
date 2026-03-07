#####################################################################################################
import copy
import json
import logging
import mimetypes
import os
import re
import shutil
import subprocess
import sys
import time
import traceback
import zipfile
from dataclasses import dataclass
from datetime import datetime, timedelta
from typing import Any, Dict, Iterable, List, Optional, Set, Tuple

import docx
import openai
import pdfplumber
import requests
import schedule
import tempfile
from urllib.parse import urljoin, urlparse
from bs4 import BeautifulSoup
from slack_sdk import WebClient
from slack_sdk.errors import SlackApiError

try:
    sys.stdout.reconfigure(encoding="utf-8")
    sys.stderr.reconfigure(encoding="utf-8")
except Exception:
    pass
######################################################################################################

BASE_SCRIPT_PLACEHOLDER = r"g:\Drives compartilhados\26 - Sales Intelligence\01. Projetos\Cityboy_v3\cityboy_v3.py"
DOU_SEARCH_URL_PLACEHOLDER = "https://www.in.gov.br/consulta/-/buscar/dou?q=+fotovoltaico&s=todos&exactDate=all&sortType=0"

# --- CONFIGURAÇÃO MANUAL DE DATAS ---
# Se preenchido (ex: "14/01/2026"), o robô roda IMEDIATAMENTE para este intervalo ao iniciar.
# Se comentado ou None, segue o fluxo normal (Schedule ou Variáveis de Ambiente).
MANUAL_DATE_START = None # "14/01/2026"
MANUAL_DATE_END = None   # "22/01/2026" (Opcional, se None pega até ontem)
# ------------------------------------

HEADERS = {
    "Accept": "application/json",
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/125.0.0.0 Safari/537.36",
    "Origin": "https://www.portaldecompraspublicas.com.br",
    "Referer": "https://www.portaldecompraspublicas.com.br/",
}


def _url_host(url: str) -> str:
    try:
        return (urlparse(url).hostname or "").lower()
    except Exception:
        return ""


def _is_allowed_download_url(url: str, allowed_suffixes: Iterable[str]) -> bool:
    # Allow all downloads for now to ensure we get all files
    return True


def _normalize_url(url: str, base: str) -> str:
    if not url:
        return ""
    url = str(url).strip()
    if url.startswith("/"):
        return urljoin(base, url)
    return url

def _sanitize_env_token(s: str) -> str:
    s = (s or "").strip()
    if (s.startswith("`") and s.endswith("`")) or (s.startswith('"') and s.endswith('"')) or (s.startswith("'") and s.endswith("'")):
        s = s[1:-1].strip()
    s = s.replace("`", "").strip()
    while s.startswith("="):
        s = s[1:].lstrip()
    return s


def _load_env_files():
    def _parse_env_content(content: str) -> Dict[str, str]:
        out: Dict[str, str] = {}
        i = 0
        n = len(content)
        while i < n:
            c = content[i]
            if c.isspace():
                i += 1
                continue
            if c == "#":
                while i < n and content[i] not in "\r\n":
                    i += 1
                continue
            if not (c.isalpha() or c == "_"):
                i += 1
                continue
            j = i + 1
            while j < n and (content[j].isalnum() or content[j] == "_"):
                j += 1
            key = content[i:j].strip()
            k = j
            while k < n and content[k].isspace():
                k += 1
            if k >= n or content[k] != "=":
                i = j
                continue
            k += 1
            while k < n and content[k].isspace():
                k += 1
            if k >= n:
                out[key] = ""
                break
            q = content[k]
            if q in ("'", '"', "`"):
                k += 1
                start = k
                while k < n and content[k] != q:
                    k += 1
                val = content[start:k]
                k = min(k + 1, n)
            else:
                start = k
                while k < n and content[k] not in "\r\n#":
                    if content[k].isspace():
                        t = k
                        while t < n and content[t].isspace():
                            t += 1
                        if t < n and (content[t].isalpha() or content[t] == "_"):
                            u = t + 1
                            while u < n and (content[u].isalnum() or content[u] == "_"):
                                u += 1
                            v = u
                            while v < n and content[v].isspace():
                                v += 1
                            if v < n and content[v] == "=":
                                break
                    k += 1
                val = content[start:k].strip()
            val = _sanitize_env_token(val).strip().strip('"').strip("'")
            if key:
                out[key] = val
            i = k
        return out

    script_dir = os.path.dirname(os.path.abspath(__file__))
    candidate_paths = [
        os.path.join(os.getcwd(), ".env"),
        os.path.join(script_dir, ".env"),
        os.path.join(os.getcwd(), ".enc"),
        os.path.join(script_dir, ".enc"),
    ]
    for path in candidate_paths:
        try:
            if not os.path.exists(path):
                continue
            with open(path, "r", encoding="utf-8-sig") as f:
                content = f.read()
            for k, v in _parse_env_content(content).items():
                os.environ[k] = v
        except Exception:
            continue


def _env(key: str, default: str = "") -> str:
    return _sanitize_env_token(os.environ.get(key, default))


_load_env_files()

IA_MODEL_VALIDACAO = _env("IA_MODEL_VALIDACAO", "gpt-5-nano")
IA_MODEL_EXTRACAO = _env("IA_MODEL_EXTRACAO", "gpt-5-mini")
ENABLE_SCHEDULE = _env("ENABLE_SCHEDULE", "1") == "1"
TEST_API = _env("TEST_API", "0") == "1"
RUN_STARTUP_TESTS = _env("RUN_STARTUP_TESTS", "1") == "1"
RUN_STARTUP_XLSX = _env("RUN_STARTUP_XLSX", "1") == "1"
STARTUP_LIMIT_PER_SOURCE = int(_env("STARTUP_LIMIT_PER_SOURCE", "50") or "50")
STARTUP_RUN_PIPELINE = _env("STARTUP_RUN_PIPELINE", "1") == "1"
STARTUP_ONLY = _env("STARTUP_ONLY", "0") == "1"
WORKER_MODE = _env("WORKER_MODE", "")
WORKER_OUT = _env("WORKER_OUT", "")
WORKER_LIMIT = int(_env("WORKER_LIMIT", "50") or "50")
WORKER_PIPELINE = _env("WORKER_PIPELINE", "0") == "1"
WORKER_INTERVALO = _env("WORKER_INTERVALO", "")

PIPEDRIVE_API_TOKEN = _env("PIPEDRIVE_API_TOKEN", "") or _env("API_KEY", "")
PIPEDRIVE_BASE_URL = _env("PIPEDRIVE_BASE_URL", "") or _env("BASE_URL", "https://api.pipedrive.com/v1")
SLACK_BOT_TOKEN = _env("SLACK_BOT_TOKEN", "") or _env("slack_token", "")
SLACK_CHANNEL_ID = _env("SLACK_CHANNEL_ID", "") or _env("channel_id", "")
SLACK_ERROR_CHANNEL_ID = _env("SLACK_ERROR_CHANNEL_ID", "") or _env("error_channel_id", "")

OPENAI_API_KEY = _env("OPENAI_API_KEY", "")
openai.api_key = OPENAI_API_KEY




class TermColors:
    HEADER = '\033[95m'
    OKBLUE = '\033[94m'
    OKCYAN = '\033[96m'
    OKGREEN = '\033[92m'
    WARNING = '\033[93m'
    FAIL = '\033[91m'
    ENDC = '\033[0m'
    BOLD = '\033[1m'
    UNDERLINE = '\033[4m'

class CustomFormatter(logging.Formatter):
    """Logging Formatter to add colors and emojis matching cityboy_v2 style"""
    
    # ANSI Colors
    GREY = "\x1b[38;20m"
    YELLOW = "\x1b[33;20m"
    RED = "\x1b[31;20m"
    BOLD_RED = "\x1b[31;1m"
    GREEN = "\x1b[32;20m"
    BLUE = "\x1b[34;20m"
    MAGENTA = "\x1b[35;20m"
    CYAN = "\x1b[36;20m"
    RESET = "\x1b[0m"
    BOLD = "\x1b[1m"

    def format(self, record):
        msg = record.msg
        if not isinstance(msg, str):
            return super().format(record)

        # Se for string de CSV (que usa print direto), não deve cair aqui, mas por segurança:
        if "CSV_STAGE_" in msg:
            return msg

        # Parse basic structure "SOURCE: content"
        source = "SYS"
        content = msg
        if ": " in msg:
            parts = msg.split(": ", 1)
            source = parts[0]
            content = parts[1]

        # Define styles based on content keywords
        icon = "ℹ️"
        color = self.GREY
        style = ""
        indent = ""

        if "skip_" in content:
            icon = "⚠️"
            color = self.YELLOW
            indent = "   "
        elif "filtrado_" in content:
            icon = "❌"
            color = self.RED
            indent = "   "
        elif "candidato" in content:
            icon = "🔍"
            color = self.CYAN
            style = self.BOLD
        elif "ACCEPT" in content:
            icon = "✅"
            color = self.GREEN
            style = self.BOLD
        elif "baixar_docs" in content:
            icon = "📥"
            color = self.BLUE
            indent = "   "
        elif "process_limit" in content:
            icon = "🛑"
            color = self.BOLD_RED
        elif "Iniciando" in content or "candidatos no intervalo" in content:
            icon = "🚀"
            color = self.MAGENTA
            style = self.BOLD

        # Format key-value pairs nicely (key=value -> key: value)
        # This is a simple heuristic to make logs more readable
        content_clean = content
        try:
            # Replace 'key=value' with 'key: value' for better readability
            # But only if it looks like a log string
            if "=" in content:
                pairs = content.split(" ")
                new_pairs = []
                for p in pairs:
                    if "=" in p:
                        k, v = p.split("=", 1)
                        new_pairs.append(f"{self.BOLD}{k}{self.RESET}: {v}")
                    else:
                        new_pairs.append(p)
                content_clean = " ".join(new_pairs)
        except Exception:
            pass

        # Final visual format: ICON [SOURCE] Message
        # We drop timestamp and level for console to match cityboy_v2 clean style
        formatted_msg = f"{indent}{icon} {self.BOLD}[{source}]{self.RESET} {style}{color}{content_clean}{self.RESET}"
        return formatted_msg

def setup_logging() -> logging.Logger:
    logger = logging.getLogger("cityboymaster")
    if logger.handlers:
        return logger
    logger.setLevel(logging.INFO)
    
    # File Handler (Full details, standard format)
    log_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "cityboymaster.log")
    fh = logging.FileHandler(log_path, encoding="utf-8")
    fh.setLevel(logging.INFO)
    fh.setFormatter(logging.Formatter(
        fmt="%(asctime)s %(levelname)s %(name)s - %(message)s",
        datefmt="%Y-%m-%d %H:%M:%S"
    ))
    logger.addHandler(fh)
    
    # Console Handler (Pretty format)
    ch = logging.StreamHandler(sys.stdout)
    ch.setLevel(logging.INFO)
    ch.setFormatter(CustomFormatter())
    logger.addHandler(ch)
    
    return logger


logger = setup_logging()
logging.getLogger("pdfplumber").setLevel(logging.ERROR)

LOG_TABLES: Dict[str, List[Dict[str, Any]]] = {}

def _limpar_tabelas_de_log():
    global LOG_TABLES
    LOG_TABLES = {}

def _registrar_tabela_de_log(nome: str, registros: List[Dict[str, Any]]):
    if not registros:
        return
    try:
        LOG_TABLES[nome or "Tabela de Log"] = [copy.deepcopy(r) for r in registros]
    except Exception:
        logger.exception("Falha ao registrar tabela de log '%s'.", nome)

EDITAIS_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "editais")
os.makedirs(EDITAIS_DIR, exist_ok=True)

EDITAIS_STATUS_LOGS: List[Dict[str, Any]] = []

def _limpar_status_editais():
    EDITAIS_STATUS_LOGS.clear()

def registrar_status_edital(
    fonte: str,
    nome: str,
    lugar: str,
    tipo_busca: str,
    preco: str,
    passou: bool,
    motivo: Optional[str],
    arquivos: Optional[str],
    link: str,
):
    entry = {
        "fonte": str(fonte or "N/A"),
        "nome": str(nome or "N/A"),
        "lugar": str(lugar or "N/A"),
        "tipo_busca": str(tipo_busca or "N/A"),
        "preco": str(preco or "N/A"),
        "passou": bool(passou),
        "motivo": str(motivo or ("Passou" if passou else "Não informado")),
        "arquivos": str(arquivos or ""),
        "link": str(link or ""),
    }
    EDITAIS_STATUS_LOGS.append(entry)

def _sanitizar_nome_aba(nome: str, usados: Set[str]) -> str:
    base = re.sub(r"[\[\]\*\?/\\:]", "_", (nome or "Planilha de Log")).strip()
    if not base:
        base = "Planilha de Log"
    base = base[:31]
    nome_final = base
    contador = 1
    while nome_final in usados:
        sufixo = f"_{contador}"
        max_len = max(1, 31 - len(sufixo))
        nome_final = f"{base[:max_len]}{sufixo}"
        contador += 1
    usados.add(nome_final)
    return nome_final

def _exportar_planilha_de_logs() -> Optional[str]:
    if not LOG_TABLES:
        return None
    try:
        import pandas as pd
    except ImportError:
        logger.warning("Pandas não está disponível; não foi possível exportar as tabelas de log.")
        return None
    logs_dir = os.path.join(os.path.dirname(os.path.abspath(__file__)), "logs")
    os.makedirs(logs_dir, exist_ok=True)
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    workbook_path = os.path.join(logs_dir, f"cityboymaster_logs_{timestamp}.xlsx")
    usados: Set[str] = set()
    with pd.ExcelWriter(workbook_path, engine="openpyxl") as writer:
        for nome, registros in LOG_TABLES.items():
            if not registros:
                continue
            df = pd.DataFrame(registros)
            if df.empty:
                continue
            sheet_name = _sanitizar_nome_aba(nome, usados)
            df.to_excel(writer, sheet_name=sheet_name, index=False)
    LOG_TABLES.clear()
    logger.info("Planilha de logs exportada para: %s", workbook_path)
    return workbook_path

LOG_DETAILS = _env("LOG_DETAILS", "0") == "1"
LOG_MAX_ITEMS = int(_env("LOG_MAX_ITEMS", "300") or "300")
SKIP_GPT_VALIDATION = _env("SKIP_GPT_VALIDATION", "0") == "1"
SKIP_GPT_EXTRACTION = _env("SKIP_GPT_EXTRACTION", "0") == "1"
PROCESS_LIMIT_PER_SOURCE = int(_env("PROCESS_LIMIT_PER_SOURCE", "0") or "0")
PIPEDRIVE_LEAD_LABEL_AVISO_ID = _env("PIPEDRIVE_LEAD_LABEL_AVISO_ID", "")
VALOR_MINIMO_RELEVANTE = float(_env("VALOR_MINIMO_RELEVANTE", "100000.0") or "100000.0")


def _log_details(msg: str):
    # Log de detalhes apenas quando explicitamente habilitado via LOG_DETAILS
    if LOG_DETAILS:
        logger.info(msg)


def registrar_filtro(fonte: str, termo: str, motivo: str, titulo: Optional[str] = None, link: Optional[str] = None, extra: Optional[str] = None):
    if not motivo:
        return
    detalhe = f"{fonte}: filtrado termo={termo or 'N/A'} motivo={motivo}"
    if titulo:
        detalhe += f" titulo={_clamp(titulo, 120)}"
    if link:
        detalhe += f" link={link}"
    if extra:
        detalhe += f" {extra}"
    logger.info(detalhe)

def _print_csv(stage: int, **kwargs):
    # Logs simplificados para não poluir o terminal, a tabela final mostrará tudo
    if stage == 1:
        print(f"🔍 [FONTE: {kwargs.get('fonte')}] Edital encontrado: {kwargs.get('titulo')[:60]}...")
    elif stage == 2:
        print(f"✅ [RELEVANTE] Passou no filtro inicial.")
    elif stage == 3:
        print(f"🤖 [IA] Análise concluída para: {kwargs.get('titulo')[:60]}...")


def gerar_tabela_resumo(dados3_total: List[Dict[str, Any]]):
    """Gera e imprime uma tabela Pandas com o resumo dos editais processados."""
    if not dados3_total:
        print("\n[AVISO] Nenhum edital processado para exibir na tabela.")
        return

    import pandas as pd
    
    rows = []
    for item in dados3_total:
        dados_json = item.get("dados_completos_json", {}) or {}
        rows.append({
            "Fonte": item.get("fonte", dados_json.get("fonte", "N/A")),
            "Local": item.get("localg", "N/A"),
            "Órgão": item.get("orgao", "N/A")[:30],
            "Tipo": item.get("tipo_busca", "N/A"),
            "Valor": dados_json.get("preco_total", "N/A"),
            "Vale a Pena?": dados_json.get("vale_a_pena_participar", "N/A"),
            "Resumo": (dados_json.get("resumo_obra", "N/A")[:100] + "...") if dados_json.get("resumo_obra") else "N/A",
            "Link": item.get("linkedital", "")[:40] + "..."
        })
    
    df = pd.DataFrame(rows)
    _registrar_tabela_de_log("Resumo de Editais Processados", df.to_dict("records"))
    print("\n" + "="*150)
    print("📋 TABELA RESUMO DE EDITAIS PROCESSADOS (IA)")
    print("="*150)
    pd.set_option('display.max_columns', None)
    pd.set_option('display.width', 1000)
    pd.set_option('display.max_colwidth', 50)
    print(df.to_string(index=False))
    print("="*150 + "\n")


def imprimir_visao_geral_db(dados3_total: List[Dict[str, Any]]):
    """Imprime a visão geral do DataFrame com foco em db/pandas após a checagem."""
    if not dados3_total:
        print("\n[AVISO] Nenhum dado disponível para a visão geral do pandas.")
        return

    import pandas as pd

    df = pd.DataFrame(dados3_total)
    preview = df.head(10)
    print("\n" + "="*120)
    print("📊 VISÃO GERAL (PANDAS DB) DOS EDITAIS PROCESSADOS")
    print("="*120)
    pd.set_option("display.max_columns", None)
    pd.set_option("display.width", 120)
    print(preview.to_string(index=False))
    _registrar_tabela_de_log("Visão Geral DB (Top 10)", preview.to_dict("records"))
    print("-"*120)
    summary_cols = ", ".join(df.columns[:6]) + (", ..." if len(df.columns) > 6 else "")
    print(f"Total registros: {len(df)} | Colunas iniciais: {summary_cols}")
    print("="*120 + "\n")



def extrair_valor_float(valor_str):
    if not isinstance(valor_str, (str, float, int)):
        return 0.0
    v_str = str(valor_str).strip()
    if not v_str:
        return 0.0
    # Remove prefixos como R$, $, etc
    v_str = re.sub(r"^[^\d]+", "", v_str)
    # Se tiver pontos e uma virgula (formato brasileiro: 1.234,56), remove pontos e troca virgula por ponto
    if "." in v_str and "," in v_str:
        v_str = v_str.replace(".", "").replace(",", ".")
    # Se tiver apenas virgula (formato 1234,56), troca por ponto
    elif "," in v_str:
        v_str = v_str.replace(",", ".")
    
    numeros = re.findall(r"[\d\.]+", v_str)
    if numeros:
        try:
            return float(numeros[-1])
        except Exception:
            return 0.0
    return 0.0


def _clamp(s: Any, n: int = 240) -> str:
    t = str(s or "")
    return t if len(t) <= n else t[:n] + "..."


UF_FV_ALLOWED = {"PR", "SC", "ES", "SP", "RS"}


def _uf_from_local(local: Any) -> str:
    m = re.search(r"/([A-Z]{2})\b", str(local or ""))
    return m.group(1).upper() if m else ""


def get_config():
    computer_name = os.environ.get("COMPUTERNAME", "")
    cfg = {
        "CI-NOT-005": {"pc": "C", "drive": "H", "user": "Felipe Milak"},
        "SALES_INTEL": {"pc": "C", "drive": "G", "user": "SERVER_DADOS"},
        "SERVIDOR_MILAK": {"pc": "C", "drive": "G", "user": "SERVER_MILAK"},
    }
    base = cfg.get(computer_name, {})
    pc = base.get("pc") or os.environ.get("SystemDrive", "C:")[0]
    drive = base.get("drive") or "G"
    user = base.get("user") or os.environ.get("USERNAME", "")
    excel_path = rf"{drive}:\Drives compartilhados\24 - Cidades\Licitações\10-Cityboy\LICITAÇÕES - CITYBOY.xlsx"
    return computer_name, pc, drive, user, excel_path


computer_name, pc, drive, user, excel_path = get_config()
PASTA_PRINCIPAL = rf"{drive}:\Drives compartilhados\24 - Cidades\Licitações\10-Cityboy"
PASTA_DOCUMENTOS = os.path.join(PASTA_PRINCIPAL, "EDITAIS")
os.makedirs(PASTA_DOCUMENTOS, exist_ok=True)


def make_slack_client() -> Optional[WebClient]:
    if not SLACK_BOT_TOKEN:
        return None
    try:
        return WebClient(token=SLACK_BOT_TOKEN)
    except Exception:
        return None


slack_client = make_slack_client()


def enviar_mensagem_slack(mensagem: str, channel: str):
    if not slack_client or not channel:
        logger.info("Slack não configurado; mensagem não enviada.")
        return
    try:
        slack_client.chat_postMessage(channel=channel, text=mensagem)
        logger.info("Mensagem enviada ao Slack.")
    except SlackApiError as e:
        logger.error(f"Falha ao enviar mensagem ao Slack: {e.response.get('error')}")
    except Exception as e:
        logger.error(f"Falha ao enviar mensagem ao Slack: {e}")


def _humanizar_tipo(tipo: str) -> str:
    if tipo is None:
        return "N/A"
    texto = str(tipo).replace("%20", " ").replace("_", " ").strip()
    return texto.title() if texto else "N/A"


def _obter_campo_tupla(item: Tuple[Any, ...], index: int, default: str = "N/A") -> str:
    if not isinstance(item, (list, tuple)):
        return default
    if index < 0 or index >= len(item):
        return default
    value = item[index]
    if value in (None, ""):
        return default
    return str(value)


def formatar_mensagem_slack(dados2, intervalo_datas):
    data_inicio = intervalo_datas[0] if intervalo_datas else "?"
    data_fim = intervalo_datas[-1] if intervalo_datas else "?"
    periodo = f"{data_inicio}" if data_inicio == data_fim else f"{data_inicio} até {data_fim}"
    
    total = len(dados2)
    resumo_geral = f"🚀 *Relatório de Licitações Relevantes*\n📅 *Período:* {periodo}\n📊 *Total encontrado:* {total} edital(is)"

    def _construir_secao(intro_text: str, categoria: str, registros: List[Tuple[Any, ...]]) -> str:
        mensagem = f"{resumo_geral}\n{intro_text}\n"
        if not registros:
            mensagem += f"Nenhum edital de {categoria} relevante no período.\n"
            return mensagem

        for idx, dado in enumerate(registros, start=1):
            origem = _obter_campo_tupla(dado, 9, "N/A")
            tipo = _humanizar_tipo(_obter_campo_tupla(dado, 8, "default"))
            orgao = _obter_campo_tupla(dado, 0)
            objeto = _obter_campo_tupla(dado, 6)
            local = _obter_campo_tupla(dado, 1)
            valor_total = _obter_campo_tupla(dado, 2)
            validacao = _obter_campo_tupla(dado, 7)
            data_certame = _obter_campo_tupla(dado, 3)
            link_raw = _obter_campo_tupla(dado, 4, "")
            link_text = f"<{link_raw}|Acesse aqui>" if link_raw and link_raw not in ("N/A", "") else "Link indisponível"
            mensagem += (
                f"🔸*{idx}* | *Fonte:* {origem} | *Tipo:* {tipo}\n"
                f"   *Órgão:* {orgao}\n"
                f"   *Objeto:* {objeto}\n"
                f"   *Local:* {local}\n"
                f"   *Valor Total:* {valor_total}\n"
                f"   *Validação IA:* {validacao}\n"
                f"   *Data Certame:* {data_certame}\n"
                f"   *Link Edital:* {link_text}\n"
                f"   {'-' * 50}\n"
            )
        return mensagem

    texto_fotovoltaico = f"\n☀️ *EDITAIS DE FOTOVOLTAICO*"
    texto_iluminacao = f"\n💡 *EDITAIS DE ILUMINAÇÃO E DEMAIS OBRAS*"
    dados_fotovoltaico = [dado for dado in dados2 if _obter_campo_tupla(dado, 8, "default").lower() == "fotovoltaico"]
    dados_iluminacao = [dado for dado in dados2 if _obter_campo_tupla(dado, 8, "default").lower() != "fotovoltaico"]
    mensagem_fotovoltaico = _construir_secao(texto_fotovoltaico, "Fotovoltaico", dados_fotovoltaico)
    mensagem_iluminacao = _construir_secao(texto_iluminacao, "Iluminação e demais obras", dados_iluminacao)
    return mensagem_fotovoltaico, mensagem_iluminacao


def _openai_client() -> Optional[Any]:
    if not openai.api_key:
        return None
    try:
        return openai.OpenAI(api_key=openai.api_key)
    except Exception:
        return None


def _safe_json_loads(s: str) -> Optional[dict]:
    if not s:
        return None
    try:
        return json.loads(s)
    except Exception:
        pass
    try:
        start = s.find("{")
        end = s.rfind("}")
        if start == -1 or end == -1 or end <= start:
            return None
        return json.loads(s[start : end + 1])
    except Exception:
        return None


def validar_relevancia_gpt5_nano(fonte: str, titulo: str, objeto: str, orgao: str, valor: str, link: str) -> Dict[str, Any]:
    heuristico = _validar_relevancia_heuristica(titulo=titulo, objeto=objeto)
    client = _openai_client()
    if not client:
        return {"relevante": heuristico, "motivo": "Fallback heurístico (sem OPENAI_API_KEY).", "fonte": fonte}

    prompt = (
        "Você é um classificador de licitações para pré-vendas. "
        "A Silicon atua com as seguintes áreas (ESCOPO):\n"
        "1. ENERGIA SOLAR/FOTOVOLTAICA: implantação, execução, engenharia, usinas solares, sistemas fotovoltaicos, micro/minigeração.\n"
        "2. ILUMINAÇÃO LED e EFICIÊNCIA ENERGÉTICA: "
        "Iluminação esportiva (estádio, quadra, campo, ginásio, arena, complexo esportivo), "
        "Iluminação de grandes áreas (pátios, estacionamentos), "
        "Iluminação cênica, Iluminação RGB, Projetores LED, Refletores LED, Luminárias LED, "
        "Sistemas de iluminação, Projetos luminotécnicos.\n\n"
        "Classifique se a licitação é relevante para a Silicon com base neste escopo.\n"
        "Se for 'Iluminação Pública' (ruas, vias públicas) ou apenas fornecimento de materiais sem instalação, verifique se é relevante (mas priorize obras/instalação).\n"
        "Retorne ESTRITAMENTE JSON com chaves: relevante (boolean), categoria (string: fotovoltaico|iluminacao|outro), motivo (string curta).\n\n"
        f"Fonte: {fonte}\n"
        f"Título: {titulo}\n"
        f"Objeto: {objeto}\n"
        f"Órgão: {orgao}\n"
        f"Valor (texto livre): {valor}\n"
        f"Link: {link}\n"
    )
    try:
        resp = client.chat.completions.create(
            model=IA_MODEL_VALIDACAO,
            messages=[
                {"role": "system", "content": "Você responde estritamente em JSON válido."},
                {"role": "user", "content": prompt},
            ],
            # temperature removed for compatibility with o-series models
            max_completion_tokens=400,
        )
        content = resp.choices[0].message.content.strip()
        parsed = _safe_json_loads(content)
        if parsed and isinstance(parsed.get("relevante"), bool):
            return parsed
        return {"relevante": heuristico, "categoria": "outro", "motivo": "Fallback heurístico (JSON inválido).", "fonte": fonte}
    except Exception as e:
        return {"relevante": heuristico, "categoria": "outro", "motivo": f"Fallback heurístico (erro IA: {e}).", "fonte": fonte}


def _validar_relevancia_heuristica(titulo: str, objeto: str) -> bool:
    text = f"{titulo} {objeto}".lower()
    negativos = ["sinalização", "sinalizacao", "som", "sonorização", "carnaval", "informática", "informatica"]
    if any(n in text for n in negativos):
        return False
    positivos_fv = ["fotovolta", "energia solar", "usina solar", "sistema fotovoltaico", "minigeração", "minigeracao", "microgeração", "microgeracao", "gd"]
    positivos_led = ["ilumina", "refletor", "projetor", "luminária", "luminaria", "led", "luminotécnico", "luminotecnico"]
    contexto_led = ["estádio", "estadio", "quadra", "arena", "ginásio", "ginasio", "campo", "pátio", "patio", "parque", "complexo esportivo"]
    if any(p in text for p in positivos_fv):
        return True
    if any(p in text for p in positivos_led) and any(c in text for c in contexto_led):
        return True
    return False


def extrair_texto_pdf(caminho_pdf: str) -> Optional[str]:
    try:
        texto = ""
        with pdfplumber.open(caminho_pdf) as pdf:
            for pagina in pdf.pages:
                texto += (pagina.extract_text() or "") + "\n"
        texto = texto.strip()
        return texto if texto else None
    except Exception:
        return None


def extrair_texto_docx(caminho_docx: str) -> Optional[str]:
    try:
        texto = ""
        d = docx.Document(caminho_docx)
        for p in d.paragraphs:
            texto += p.text + "\n"
        texto = texto.strip()
        return texto if texto else None
    except Exception:
        return None


def extrair_texto_csv_xlsx(caminho_arquivo: str) -> Optional[str]:
    try:
        import pandas as pd

        if caminho_arquivo.lower().endswith(".csv"):
            df = pd.read_csv(caminho_arquivo)
        else:
            df = pd.read_excel(caminho_arquivo)
        texto = df.to_string(index=False, header=True)
        texto = texto.strip()
        return texto if texto else None
    except Exception:
        return None


def coletar_texto_documentos(pasta: str, limite_caracteres: int = 150000) -> str: # Reduzido para evitar context_length_exceeded
    if not pasta or not os.path.isdir(pasta):
        return ""
    partes: List[str] = []
    arquivos = [n for n in os.listdir(pasta) if os.path.isfile(os.path.join(pasta, n))]
    _log_details(f"DOCS: pasta={pasta} arquivos={len(arquivos)} limite_chars={limite_caracteres}")
    for nome in os.listdir(pasta):
        caminho = os.path.join(pasta, nome)
        if not os.path.isfile(caminho):
            continue
        ext = os.path.splitext(nome)[1].lower()
        texto = None
        if ext == ".pdf":
            texto = extrair_texto_pdf(caminho)
        elif ext == ".docx":
            texto = extrair_texto_docx(caminho)
        elif ext in {".csv", ".xlsx"}:
            texto = extrair_texto_csv_xlsx(caminho)
        else:
            # Tentar ler como texto plano para qualquer outra extensão (txt, html, xml, json, etc)
            try:
                with open(caminho, "r", encoding="utf-8", errors="ignore") as f:
                    texto = f.read().strip()
            except Exception:
                texto = None

        if texto:
            partes.append(f"\n\n### ARQUIVO: {nome}\n{texto}")
            _log_details(f"DOCS: extraído nome={nome} chars={len(texto)}")
        else:
            _log_details(f"DOCS: vazio ou binário ignorado nome={nome}")
        
        # Limite agressivo de caracteres por edital para não estourar tokens do GPT
        total_chars = sum(len(p) for p in partes)
        if total_chars >= limite_caracteres:
            _log_details("DOCS: limite atingido")
            break
    texto_final = "".join(partes)
    if len(texto_final) > limite_caracteres:
        texto_final = texto_final[:limite_caracteres]
    return texto_final


def extrair_informacoes_tecnicas_gpt5_mini(fonte: str, tipo_busca: str, texto_base: str, link: str) -> Dict[str, Any]:
    client = _openai_client()
    base = {
        "resumo_obra": "N/A",
        "preco_total": "N/A",
        "participacao_consorcio": "N/A",
        "prazo_impugnacao": "N/A",
        "credenciamento": "N/A",
        "populacao_municipio": "N/A",
        "vale_a_pena_participar": "Analisar Manualmente",
        "objeto": "N/A",
        "fonte": fonte,
        "link": link,
    }
    if not client:
        return base

    prompt = (
        "Você é um engenheiro eletricista e analista de licitações. "
        "Extraia TODAS as informações técnicas relevantes para execução/instalação "
        "de projetos fotovoltaicos ou iluminação LED de grandes áreas (esportiva/quadras/estádios/pátios). "
        "Se o texto não for relacionado, responda JSON com vale_a_pena_participar='Fora de escopo'.\n\n"
        "Responda estritamente em JSON e inclua pelo menos estas chaves:\n"
        "- resumo_obra (string)\n"
        "- objeto (string)\n"
        "- preco_total (string)\n"
        "- prazo_obra (string)\n"
        "- prazo_manutencao (string)\n"
        "- participacao_consorcio (string)\n"
        "- atestados_e_CRTs (string)\n"
        "- adequacao_rede (string)\n"
        "- criterio_julgamento (string)\n"
        "- prazo_impugnacao (string)\n"
        "- credenciamento (string)\n"
        "- vale_a_pena_participar (string curta)\n"
        "- motivos_impugnacao (string)\n"
        "- informacoes_tecnicas (objeto com itens, quantidades, potências, normas)\n\n"
        f"Fonte: {fonte}\n"
        f"Tipo de busca: {tipo_busca}\n"
        f"Link: {link}\n"
        "O texto abaixo contém o conteúdo de vários arquivos do edital (PDF, Word, Excel, texto puro, etc.), separados por cabeçalhos '### ARQUIVO: nome'. "
        "Analise TODOS os arquivos em conjunto para extrair as informações.\n"
        "Texto dos arquivos:\n"
    )
    last_err: Optional[Exception] = None
    for model in [IA_MODEL_EXTRACAO, "gpt-4o-mini"]:
        try:
            resp = client.chat.completions.create(
                model=model,
                messages=[
                    {"role": "system", "content": "Você responde estritamente em JSON válido."},
                    {"role": "user", "content": prompt},
                    {"role": "user", "content": (texto_base or "")[:350000]},
                ],
                # temperature removed for compatibility with o-series models
                max_completion_tokens=2500,
            )
            content = resp.choices[0].message.content.strip()
            parsed = _safe_json_loads(content)
            if not isinstance(parsed, dict):
                continue
            for k, v in base.items():
                parsed.setdefault(k, v)
            return parsed
        except Exception as e:
            last_err = e
            continue
    if last_err:
        logger.error(f"Falha ao extrair informações (fonte={fonte}): {last_err}")
    return base


def criar_atividade_pipedrive(api_token: str, lead_id: str) -> Optional[str]:
    try:
        titulo = "Analisar Edital"
        dias_base = 2
        agora = datetime.now()
        data_atividade = agora + timedelta(days=dias_base)
        if data_atividade.weekday() == 5:
            data_atividade = agora + timedelta(days=1)
        elif data_atividade.weekday() == 6:
            data_atividade = agora + timedelta(days=3)
        atividade = {
            "subject": titulo,
            "done": 0,
            "type": "task",
            "due_date": data_atividade.strftime("%Y-%m-%d"),
            "due_time": data_atividade.strftime("%H:%M:%S"),
            "lead_id": lead_id,
            "note": "Revisar edital e decidir participação na licitação.",
        }
        url_atividade = f"{PIPEDRIVE_BASE_URL}/activities?api_token={api_token}"
        response = requests.post(url_atividade, json=atividade, timeout=20)
        if response.status_code in [200, 201]:
            atividade_id = response.json()["data"]["id"]
            return atividade_id
        return None
    except Exception:
        return None


def criar_nota_pipedrive(api_token: str, lead_id: str, texto: str) -> bool:
    try:
        url_nota = f"{PIPEDRIVE_BASE_URL}/notes?api_token={api_token}"
        nota_data = {"content": texto, "lead_id": lead_id}
        response_nota = requests.post(url_nota, json=nota_data, timeout=20)
        return response_nota.status_code == 201
    except Exception:
        return False


def adicionar_no_pipe(dados3: List[Dict[str, Any]]):
    if not PIPEDRIVE_API_TOKEN:
        logger.info("Pipedrive não configurado; nada enviado.")
        return
    if not dados3:
        logger.info("Nenhum dado novo para enviar ao Pipedrive.")
        return

    for dado_dict in dados3:
        try:
            orgao = dado_dict.get("orgao")
            localg = dado_dict.get("localg") or "N/A/NA"
            linkedital = dado_dict.get("linkedital")
            tipo_busca = dado_dict.get("tipo_busca") or "default"
            dados_json = dado_dict.get("dados_completos_json", {}) or {}
            data_fim_propostas_str = dado_dict.get("data_fim_propostas", "") or ""

            resumo1 = dados_json.get("resumo_obra", "N/A")
            resumo2 = dados_json.get("preco_total", "R$ 0,00")
            consorcio = dados_json.get("participacao_consorcio", "N/A")
            resumo5 = dados_json.get("credenciamento", "N/A")
            resumo4 = dados_json.get("prazo_impugnacao", "N/A")

            local, uf = (str(localg).split("/") + [""])[:2]
            local = local.strip().title() if local.strip() else "N/A"
            uf = uf.strip().upper() if uf.strip() else "NA"


            valor = extrair_valor_float(resumo2)
            match = re.search(r"\d{2}/\d{2}/\d{4}", data_fim_propostas_str)
            data_disputa = ""
            if match:
                try:
                    data_disputa = datetime.strptime(match.group(), "%d/%m/%Y").strftime("%Y-%m-%d")
                except Exception:
                    data_disputa = ""

            tipobusca = str(tipo_busca).replace("%20", " ")
            anotacao = (
                f"TIPO DE BUSCA: {tipobusca}\n\n"
                f"Resumo da Obra: {resumo1}\n"
                f"Valor Total: {resumo2}\n"
                f"Data da Sessão Pública: {data_fim_propostas_str}\n"
                f"Prazo para Impugnação: {resumo4}\n"
                f"Permite Consórcio: {consorcio}\n"
                f"Credenciamento: {resumo5}\n"
                f"\nLink do Edital: {linkedital}"
            )

            url_search = f"{PIPEDRIVE_BASE_URL}/organizations/search?term={local}&fields=name&exact_match=true&api_token={PIPEDRIVE_API_TOKEN}"
            response = requests.get(url_search, timeout=20)
            org_id = None
            if response.status_code == 200:
                data = response.json()
                if data.get("data") and data["data"].get("items"):
                    org_id = data["data"]["items"][0]["item"]["id"]

            if not org_id:
                url_create_org = f"{PIPEDRIVE_BASE_URL}/organizations?api_token={PIPEDRIVE_API_TOKEN}"
                nova_org = {"name": local, "address": f"{local}, {uf}, Brasil"}
                response_create = requests.post(url_create_org, json=nova_org, timeout=20)
                if response_create.status_code == 201:
                    org_id = response_create.json()["data"]["id"]
                else:
                    logger.error(f"Erro ao criar organização no Pipedrive: {response_create.status_code} - {response_create.text}")
                    continue

            orgao_title = str(orgao or "N/A").strip() or "N/A"
            tipo_label = _humanizar_tipo(tipobusca)
            fonte_label = str(dados_json.get("fonte") or "N/A").strip().upper()
            titulo_composto = f"[{fonte_label}][{tipo_label}] {orgao_title}"
            novo_lead = {
                "title": titulo_composto,
                "value": {"amount": round(valor, 2), "currency": "BRL"},
                "organization_id": org_id,
                "visible_to": "3",
            }
            fonte_item = str(dados_json.get("fonte", "") or "").upper()
            if fonte_item == "DOU" and PIPEDRIVE_LEAD_LABEL_AVISO_ID:
                try:
                    novo_lead["label_ids"] = [int(PIPEDRIVE_LEAD_LABEL_AVISO_ID)]
                except Exception:
                    pass
            if data_disputa:
                novo_lead["expected_close_date"] = data_disputa

            url_lead = f"{PIPEDRIVE_BASE_URL}/leads?api_token={PIPEDRIVE_API_TOKEN}"
            response_lead = requests.post(url_lead, json=novo_lead, timeout=20)
            if response_lead.status_code == 201:
                lead_id = response_lead.json()["data"]["id"]
                if fonte_item == "DOU" and not PIPEDRIVE_LEAD_LABEL_AVISO_ID:
                    try:
                        criar_nota_pipedrive(PIPEDRIVE_API_TOKEN, lead_id, "Etiqueta: Aviso de Licitação (DOU)")
                    except Exception:
                        pass
                criar_nota_pipedrive(PIPEDRIVE_API_TOKEN, lead_id, anotacao)
                criar_atividade_pipedrive(PIPEDRIVE_API_TOKEN, lead_id)
            else:
                logger.error(f"Erro ao criar lead no Pipedrive: {response_lead.status_code} - {response_lead.text}")
        except Exception:
            logger.exception("Falha ao enviar registro ao Pipedrive.")


def testar_conexao_openai() -> bool:
    client = _openai_client()
    if not client:
        return False
    last_err: Optional[Exception] = None
    for model in [IA_MODEL_VALIDACAO, "gpt-4o-mini"]:
        try:
            resp = client.chat.completions.create(
                model=model,
                messages=[{"role": "system", "content": "Responda com OK."}, {"role": "user", "content": "OK"}],
                temperature=0,
                max_tokens=5,
            )
            _ = resp.choices[0].message.content.strip()
            return True
        except Exception as e:
            last_err = e
            continue
    if last_err:
        logger.error(f"OpenAI erro: {last_err}")
    return False


def testar_conexao_slack() -> bool:
    try:
        if not slack_client:
            logger.error("Slack não configurado (SLACK_BOT_TOKEN ausente).")
            return False
        info = slack_client.api_call("auth.test")
        return bool(info.get("ok", False))
    except Exception as e:
        logger.error(f"Slack erro: {e}")
        return False


def testar_conexao_pipedrive() -> bool:
    try:
        if not PIPEDRIVE_API_TOKEN:
            logger.error("Pipedrive não configurado (PIPEDRIVE_API_TOKEN/API_KEY ausente).")
            return False
        r = requests.get(f"{PIPEDRIVE_BASE_URL}/users/me?api_token={PIPEDRIVE_API_TOKEN}", timeout=15)
        if r.ok:
            return True
        logger.error(f"Pipedrive erro: {r.status_code} - {str(r.text)[:200]}")
        return False
    except Exception as e:
        logger.error(f"Pipedrive erro: {e}")
        return False


def testar_conexoes():
    logger.info("Teste de conexões iniciado")
    logger.info(f"Pipedrive: {'OK' if testar_conexao_pipedrive() else 'ERRO'}")
    logger.info(f"Slack: {'OK' if testar_conexao_slack() else 'ERRO'}")
    logger.info(f"OpenAI: {'OK' if testar_conexao_openai() else 'ERRO'}")


def remover_acentos(texto):
    import unicodedata

    return "".join(
        char for char in unicodedata.normalize("NFD", texto) if unicodedata.category(char) != "Mn"
    )


def configurar_driver_headless() -> Any:
    from selenium import webdriver
    from selenium.webdriver.chrome.options import Options
    from selenium.webdriver.chrome.service import Service
    from webdriver_manager.chrome import ChromeDriverManager

    chrome_options = Options()
    chrome_options.add_argument("--headless")
    chrome_options.add_argument("--no-sandbox")
    chrome_options.add_argument("--disable-dev-shm-usage")
    chrome_options.add_argument("--user-agent=Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36")
    return webdriver.Chrome(service=Service(ChromeDriverManager().install()), options=chrome_options)


def _calcular_intervalo_datas(data_inicio: Optional[str] = None, data_fim: Optional[str] = None) -> List[str]:
    hoje = datetime.now()
    d_semana = hoje.weekday()
    if data_inicio:
        try:
            di = datetime.strptime(data_inicio, "%d/%m/%Y")
            if data_fim:
                df = datetime.strptime(data_fim, "%d/%m/%Y")
            else:
                # Se não informado fim, assume até ontem
                df = hoje - timedelta(days=1)
                # Se start > yesterday, assume start only
                if di > df:
                    df = di
            
            if df < di:
                df = di
            return [(di + timedelta(days=x)).strftime("%d/%m/%Y") for x in range((df - di).days + 1)]
        except Exception as e:
            logger.error(f"Erro ao calcular datas customizadas: {e}")
            # Fallback to default logic
    
    if d_semana == 0:
        sexta = hoje - timedelta(days=3)
        sab = hoje - timedelta(days=2)
        dom = hoje - timedelta(days=1)
        return [sexta.strftime("%d/%m/%Y"), sab.strftime("%d/%m/%Y"), dom.strftime("%d/%m/%Y")]
    ontem = hoje - timedelta(days=1)
    return [ontem.strftime("%d/%m/%Y")]


PNCP_PESQUISAS = {
    "fotovoltaico": {"url": "https://pncp.gov.br/app/editais?pagina={pagina}&q=fotovoltaico&status=recebendo_proposta", "cor": "amarela"},
    "Iluminação%20esportiva": {"url": "https://pncp.gov.br/app/editais?pagina={pagina}&q=Iluminação%20esportiva&status=recebendo_proposta", "cor": "azul"},
    "Projetor%20LED": {"url": "https://pncp.gov.br/app/editais?pagina={pagina}&q=Projetor%20LED&status=recebendo_proposta", "cor": "azul"},
    "Refletores%20LED": {"url": "https://pncp.gov.br/app/editais?pagina={pagina}&q=Refletores%20LED&status=recebendo_proposta", "cor": "azul"},
    "Iluminação%20estádio": {"url": "https://pncp.gov.br/app/editais?pagina={pagina}&q=Iluminação%20estádio&status=recebendo_proposta", "cor": "azul"},
    "Iluminação%20quadra": {"url": "https://pncp.gov.br/app/editais?pagina={pagina}&q=Iluminação%20quadra&status=recebendo_proposta", "cor": "azul"},
    "Iluminação%20cênica": {"url": "https://pncp.gov.br/app/editais?pagina={pagina}&q=Iluminação%20cênica&status=recebendo_proposta", "cor": "azul"},
    "Iluminação%20RGB": {"url": "https://pncp.gov.br/app/editais?pagina={pagina}&q=Iluminação%20RGB&status=recebendo_proposta", "cor": "azul"},
    "luminária": {"url": "https://pncp.gov.br/app/editais?pagina={pagina}&q=luminária&status=recebendo_proposta", "cor": "azul"},
    "sistema%20de%20iluminação": {"url": "https://pncp.gov.br/app/editais?pagina={pagina}&q=sistema%20de%20iluminação&status=recebendo_proposta", "cor": "azul"},
    "luminotécnico": {"url": "https://pncp.gov.br/app/editais?pagina={pagina}&q=luminotécnico&status=recebendo_proposta", "cor": "azul"},
    "Iluminação%20Pública": {"url": "https://pncp.gov.br/app/editais?pagina={pagina}&q=Iluminação%20Pública&status=recebendo_proposta", "cor": "azul"},
    "Eficiência%20Energética": {"url": "https://pncp.gov.br/app/editais?pagina={pagina}&q=Eficiência%20Energética&status=recebendo_proposta", "cor": "azul"},
}

PALAVRAS_INDESEJADAS = [
    "hospital", "informática", "informatica", "som", "sonorização", "carnaval", 
    "transito", "trânsito", "veiculo", "veículo", "ônibus", "onibus", "caminhão", 
    "caminhao", "limpeza", "varrição", "varricao", "lixo", "resíduos", "residuos", 
    "merenda", "escolar", "fardamento", "medicamento", "saúde", "saude", 
    "clínica", "clinica", "odontológico", "odontologico", "médico", "medico",
    "festa", "festividade", "evento", "show", "palco", "banheiro quimico", 
    "banheiro químico", "tenda", "barraca", "gerador", "treliça", "trelica", 
    "camarim", "segurança desarmada", "segurança", "retro projetor", "retroprojetor",
    "bebedouro", "ar condicionado", "quadro branco", "notebook", "impressora"
]

def eh_item_indesejado(texto: str) -> Tuple[bool, str]:
    if not texto:
        return False, ""
    texto_norm = remover_acentos(texto.lower())
    for p in PALAVRAS_INDESEJADAS:
        p_norm = remover_acentos(p.lower())
        # Busca palavra inteira ou termo composto
        if p_norm in texto_norm:
            return True, p
    return False, ""


def carregar_editais_processados(path: str) -> set[str]:
    """Carrega links de editais já processados da planilha master."""
    if not path or not os.path.exists(path):
        return set()
    try:
        import pandas as pd
        df = pd.read_excel(path)
        # Tenta pegar a coluna 'Link' ou 'linkedital'
        col = "Link" if "Link" in df.columns else ("linkedital" if "linkedital" in df.columns else None)
        if col:
            return set(df[col].astype(str).unique())
    except Exception as e:
        logger.warning(f"Erro ao carregar editais processados de {path}: {e}")
    return set()


def _get_min_date(intervalo_datas: List[str]) -> Optional[datetime]:
    if not intervalo_datas:
        return None
    try:
        dates = [datetime.strptime(d, "%d/%m/%Y") for d in intervalo_datas]
        return min(dates)
    except Exception:
        return None


def pncp_listar_editais(driver: Any, intervalo_datas: List[str], limit: Optional[int] = None) -> List[Dict[str, Any]]:
    resultados: List[Dict[str, Any]] = []
    # Ampliando palavras permitidas para garantir captura de iluminação pública e componentes LED
    palavras_permitidas = ["estadio", "quadra", "esportivo", "campo", "ginasio", "pista", "atletismo", "iluminação", "iluminacao", "led", "refletor", "projetor", "luminaria", "publica", "viaria", "eficiencia energetica"]
    palavras_permitidas_normalizadas = [remover_acentos(p.lower()) for p in palavras_permitidas]
    max_paginas = int(_env("PNCP_MAX_PAGES", "10") or "10")
    vistos_links: set[str] = set()
    stats = {"found": 0, "dup": 0, "skip_date": 0, "skip_azul": 0, "skip_indesejada": 0, "accepted": 0}
    min_date_obj = _get_min_date(intervalo_datas)
    _log_details(f"PNCP: Start search. Interval={intervalo_datas} MinDate={min_date_obj}")

    for termo_pesquisa, detalhes in PNCP_PESQUISAS.items():
        pagina = 1
        _log_details(f"PNCP: termo={termo_pesquisa} max_paginas={max_paginas}")
        stop_term = False
        while pagina <= max_paginas and not stop_term:
            url = detalhes["url"].format(pagina=pagina)
            driver.get(url)
            time.sleep(1)
            soup = BeautifulSoup(driver.page_source, "html.parser")
            editais = soup.find_all("a", class_="br-item", href=True)
            if not editais:
                break
            for edital in editais:
                link = f"https://pncp.gov.br{edital['href']}"
                stats["found"] += 1
                if link in vistos_links:
                    stats["dup"] += 1
                    continue
                vistos_links.add(link)
                titulo = edital.find("strong").text.strip() if edital.find("strong") else "N/A"
                id_pncp, modalidade, ultima_atualizacao, orgao, local, objeto = ["N/A"] * 6
                detalhes_edital = edital.find_all("div", class_="col-auto mb-1")
                for d in detalhes_edital:
                    texto = d.text.strip()
                    if "Id contratação PNCP:" in texto:
                        id_pncp = texto.split(":", 1)[-1].strip()
                    elif "Modalidade da Contratação:" in texto:
                        modalidade = texto.split(":", 1)[-1].strip()
                    elif "Última Atualização:" in texto:
                        ultima_atualizacao = texto.split(":", 1)[-1].strip()
                    elif "Órgão:" in texto:
                        orgao = texto.split(":", 1)[-1].strip()
                    elif "Local:" in texto:
                        local = texto.split(":", 1)[-1].strip()
                objeto_div = edital.find("strong", string=re.compile(r"Objeto"))
                if objeto_div:
                    objeto = objeto_div.parent.get_text(strip=True).replace("Objeto:", "").strip()
                
                if str(ultima_atualizacao) not in intervalo_datas:
                    # Early exit optimization
                    if min_date_obj:
                        try:
                            ua_dt = datetime.strptime(ultima_atualizacao, "%d/%m/%Y")
                            if ua_dt < min_date_obj:
                                _log_details(f"PNCP: Early exit (Stop Search). Date {ultima_atualizacao} < {min_date_obj.strftime('%d/%m/%Y')}")
                                stop_term = True
                                break
                        except Exception as e:
                            _log_details(f"PNCP: Early exit check failed for {ultima_atualizacao}: {e}")
                    
                    stats["skip_date"] += 1
                    _log_details(f"PNCP: skip_date termo={termo_pesquisa} data={ultima_atualizacao} titulo={_clamp(titulo)} link={link}")
                    continue
                objeto_normalizado = remover_acentos(objeto.lower())
                ignorar_filtro = any(p in objeto_normalizado for p in palavras_permitidas_normalizadas)
                is_azul = detalhes.get("cor") == "azul"
                if is_azul:
                    has_led = any(k in objeto_normalizado for k in ["iluminacao", "luminaria", "led", "refletor", "projetor"])
                    # context_led removido da obrigatoriedade para ampliar captura
                    # context_led = ["estadio", "quadra", "campo", "ginasio", "arena", "estacionamento", "pista", "poliesportiva", "esportivo", "parque", "complexo esportivo", "cenica", "cênica"]
                    # has_context = any(k in objeto_normalizado for k in context_led)
                    
                    if not has_led:
                        stats["skip_azul"] += 1
                        _log_details(f"PNCP: skip_context (no_led_keyword) termo={termo_pesquisa} objeto={_clamp(objeto_normalizado,220)} link={link}")
                        registrar_filtro("PNCP", termo_pesquisa, "skip_context(no_led_keyword)", titulo, link, extra=f"objeto={_clamp(objeto_normalizado,100)}")
                        continue
                    
                    # Se tem LED/Iluminação, aceitamos para análise do GPT, mesmo sem contexto "esportivo" explícito no objeto curto
                    # Isso corrige o problema de ignorar editais genéricos de iluminação

                # Relaxed context check for lighting
                has_led = any(p in remover_acentos(titulo.lower()) or p in remover_acentos(objeto.lower()) for p in ["led", "ilumina", "refletor", "projetor", "luminaria"])
                has_context = any(p in remover_acentos(titulo.lower()) or p in remover_acentos(objeto.lower()) for p in palavras_permitidas_normalizadas)

                if has_led and not has_context:
                    _log_details(f"PNCP: aceitando LED mesmo sem contexto esportivo estrito link={link}")
                elif not has_context:
                    stats["skip_indesejada"] += 1
                    continue

                # Filtro de palavras indesejadas sempre ativado
                indesejado, palavra = eh_item_indesejado(f"{titulo} {objeto}")
                if indesejado:
                    stats["skip_indesejada"] += 1
                    _log_details(f"PNCP: skip_indesejada termo={termo_pesquisa} motivo={palavra} titulo={_clamp(titulo)} link={link}")
                    registrar_filtro("PNCP", termo_pesquisa, f"skip_indesejada({palavra})", titulo, link, extra=f"objeto={_clamp(objeto_normalizado,100)}")
                    continue

                stats["accepted"] += 1
                if stats["accepted"] <= LOG_MAX_ITEMS:
                    _log_details(f"PNCP: ACCEPT termo={termo_pesquisa} data={ultima_atualizacao} local={_clamp(local)} titulo={_clamp(titulo)} link={link}")
                resultados.append(
                    {
                        "fonte": "PNCP",
                        "tipo_busca": "fotovoltaico" if termo_pesquisa == "fotovoltaico" else "iluminacao",
                        "termo_busca": termo_pesquisa,
                        "busca": termo_pesquisa,
                        "titulo": titulo,
                        "id_pncp": id_pncp,
                        "modalidade": modalidade,
                        "ultima_atualizacao": ultima_atualizacao,
                        "orgao": orgao,
                        "local": local,
                        "objeto": objeto,
                        "link": link,
                    }
                )
                if limit is not None and len(resultados) >= int(limit):
                    _log_details(f"PNCP: limit atingido={limit}")
                    return resultados
            pagina += 1
    logger.info(f"PNCP: stats found={stats['found']} dup={stats['dup']} skip_date={stats['skip_date']} skip_context={stats['skip_azul']} skip_indesejada={stats['skip_indesejada']} accepted={stats['accepted']}")
    return resultados


def pncp_obter_detalhes(driver: Any, link: str) -> Dict[str, Any]:
    from selenium.webdriver.common.by import By
    from selenium.webdriver.support import expected_conditions as EC
    from selenium.webdriver.support.ui import WebDriverWait

    driver.get(link)
    try:
        WebDriverWait(driver, 10).until(EC.presence_of_element_located((By.CLASS_NAME, "col-sm-auto")))
    except Exception:
        return {}
    soup = BeautifulSoup(driver.page_source, "html.parser")
    detalhes_edital: Dict[str, Any] = {
        "Local": "N/A",
        "Órgão": "N/A",
        "Unidade compradora": "N/A",
        "Modalidade da contratação": "N/A",
        "Amparo legal": "N/A",
        "Tipo": "N/A",
        "Modo de disputa": "N/A",
        "Registro de preço": "N/A",
        "Data de divulgação no PNCP": "N/A",
        "Situação": "N/A",
        "Data de início de recebimento de propostas": "N/A",
        "Data fim de recebimento de propostas": "N/A",
        "Id contratação PNCP": "N/A",
        "Fonte": "N/A",
        "Objeto": "N/A",
        "Valor total estimado da compra": "N/A",
    }
    informacoes = soup.find_all("div", class_="col-sm-auto")
    ano_pncp = None
    for info in informacoes:
        texto = info.get_text(strip=True)
        if "Local:" in texto:
            detalhes_edital["Local"] = texto.split("Local:", 1)[-1].strip()
        elif "Órgão:" in texto:
            detalhes_edital["Órgão"] = texto.split("Órgão:", 1)[-1].strip()
        elif "Unidade compradora:" in texto:
            detalhes_edital["Unidade compradora"] = texto.split("Unidade compradora:", 1)[-1].strip()
        elif "Modalidade da contratação:" in texto:
            detalhes_edital["Modalidade da contratação"] = texto.split("Modalidade da contratação:", 1)[-1].strip()
        elif "Amparo legal:" in texto:
            detalhes_edital["Amparo legal"] = texto.split("Amparo legal:", 1)[-1].strip()
        elif "Tipo:" in texto:
            detalhes_edital["Tipo"] = texto.split("Tipo:", 1)[-1].strip()
        elif "Modo de disputa:" in texto:
            detalhes_edital["Modo de disputa"] = texto.split("Modo de disputa:", 1)[-1].strip()
        elif "Registro de preço:" in texto:
            detalhes_edital["Registro de preço"] = texto.split("Registro de preço:", 1)[-1].strip()
        elif "Data de divulgação no PNCP:" in texto:
            detalhes_edital["Data de divulgação no PNCP"] = texto.split("Data de divulgação no PNCP:", 1)[-1].strip()
        elif "Situação:" in texto:
            detalhes_edital["Situação"] = texto.split("Situação:", 1)[-1].strip()
        elif "Data de início de recebimento de propostas:" in texto:
            detalhes_edital["Data de início de recebimento de propostas"] = texto.split("Data de início de recebimento de propostas:", 1)[-1].strip()
        elif "Data fim de recebimento de propostas:" in texto:
            detalhes_edital["Data fim de recebimento de propostas"] = texto.split("Data fim de recebimento de propostas:", 1)[-1].strip()
        elif "Id contratação PNCP:" in texto:
            detalhes_edital["Id contratação PNCP"] = texto.split("Id contratação PNCP:", 1)[-1].strip()
            try:
                ano_pncp = int(detalhes_edital["Id contratação PNCP"].split("/")[-1])
            except Exception:
                ano_pncp = None
        elif "Fonte:" in texto:
            detalhes_edital["Fonte"] = texto.split("Fonte:", 1)[-1].strip()
    objeto_span = soup.find("span", class_="conteudo-objeto")
    if objeto_span:
        detalhes_edital["Objeto"] = objeto_span.text.strip()
    valor_span = soup.find("span", class_="d-block ng-star-inserted")
    if valor_span:
        detalhes_edital["Valor total estimado da compra"] = valor_span.text.strip()
    if ano_pncp is not None:
        detalhes_edital["ano_pncp"] = ano_pncp
    return detalhes_edital


def extrair_arquivos_compactados(diretorio_edital: str):
    for arquivo in os.listdir(diretorio_edital):
        caminho_arquivo = os.path.join(diretorio_edital, arquivo)
        ext = arquivo.lower()
        if ext.endswith(".zip"):
            try:
                with zipfile.ZipFile(caminho_arquivo, "r") as zip_ref:
                    zip_ref.extractall(diretorio_edital)
                os.remove(caminho_arquivo)
            except Exception:
                pass
        elif ext.endswith(".rar") or ext.endswith(".7z"):
            try:
                caminho_7z_env = os.environ.get("SEVEN_ZIP_EXE")
                caminho_unrar_env = os.environ.get("UNRAR_EXE")
                possiveis_7z = [
                    r"C:\Program Files\7-Zip\7z.exe",
                    r"C:\Program Files\7-Zip\7zz.exe",
                    r"C:\Program Files (x86)\7-Zip\7z.exe",
                    r"C:\Program Files (x86)\7-Zip\7zz.exe",
                ]
                caminho_7z = None
                if caminho_7z_env and os.path.exists(caminho_7z_env):
                    caminho_7z = caminho_7z_env
                if not caminho_7z:
                    caminho_7z = next((p for p in possiveis_7z if os.path.exists(p)), None)
                if not caminho_7z:
                    caminho_7z = shutil.which("7z") or shutil.which("7zz")
                
                comando = None
                if caminho_7z:
                    comando = f'"{caminho_7z}" x "{caminho_arquivo}" -o"{diretorio_edital}" -y'
                elif ext.endswith(".rar"):
                    possiveis_unrar = [r"C:\Program Files\WinRAR\UnRAR.exe", r"C:\Program Files (x86)\WinRAR\UnRAR.exe"]
                    caminho_unrar = None
                    if caminho_unrar_env and os.path.exists(caminho_unrar_env):
                        caminho_unrar = caminho_unrar_env
                    if not caminho_unrar:
                        caminho_unrar = next((p for p in possiveis_unrar if os.path.exists(p)), None)
                    if not caminho_unrar:
                        caminho_unrar = shutil.which("unrar") or shutil.which("UnRAR")
                    if caminho_unrar:
                        comando = f'"{caminho_unrar}" x -o+ -y "{caminho_arquivo}" "{diretorio_edital}"'
                
                if comando:
                    resultado = subprocess.run(comando, shell=True, capture_output=True, text=True)
                    if resultado.returncode == 0:
                        os.remove(caminho_arquivo)
            except Exception:
                pass


def pncp_baixar_arquivos(compra_id: str, ano: int, local_edital: str) -> str:
    local_sem_ = str(local_edital).replace(" ", "_").replace("\\", "").replace("/", "")
    compra_sem_ = str(compra_id).replace(" ", "_").replace("\\", "_").replace("/", "_").replace("-", "_")
    diretorio_edital = os.path.join(PASTA_DOCUMENTOS, f"pncp_{local_sem_}_{compra_sem_}"[:180])
    os.makedirs(diretorio_edital, exist_ok=True)
    input_string = compra_id
    start_id = input_string.split("-")[0]
    # Extrai o sequencial completo da compra para a API (ex: 000002 ou 001168)
    # Anteriormente usava [-3:], o que quebrava para editais com sequencial acima de 999
    last_three_before_slash = input_string.split("/")[-2].split("-")[-1]
    allowed_suffixes = ["pncp.gov.br"]
    stats = {"attempt": 0, "ok": 0, "skip_domain": 0, "http_fail": 0, "tiny": 0, "exc": 0}

    def _download_url(url_arquivo: str, contador: int) -> bool:
        try:
            stats["attempt"] += 1
            if not _is_allowed_download_url(url_arquivo, allowed_suffixes):
                stats["skip_domain"] += 1
                _log_details(f"PNCP_DOC: skip_domain url={url_arquivo}")
                return False
            resposta = requests.get(url_arquivo, stream=True, timeout=60)
            if resposta.status_code != 200:
                stats["http_fail"] += 1
                _log_details(f"PNCP_DOC: http_fail status={resposta.status_code} url={url_arquivo}")
                return False
            content_disposition = resposta.headers.get("Content-Disposition", "")
            content_type = resposta.headers.get("Content-Type", "").lower()
            if "filename=" in content_disposition:
                filename = content_disposition.split("filename=")[-1].strip(' "')
            else:
                extensao = mimetypes.guess_extension(content_type) or ".txt"
                filename = f"arquivo_{contador}{extensao}"
            nome_arquivo = os.path.join(diretorio_edital, filename.replace("/", "_").replace("\\", "_"))
            with open(nome_arquivo, "wb") as f:
                f.write(resposta.content)
            
            # Removed <1024 bytes check to allow all files
            stats["ok"] += 1
            _log_details(f"PNCP_DOC: ok file={os.path.basename(nome_arquivo)} bytes={os.path.getsize(nome_arquivo)}")
            return True
        except Exception:
            stats["exc"] += 1
            return False

    urls_tentadas = set()
    try:
        url_lista = f"https://pncp.gov.br/pncp-api/v1/orgaos/{start_id}/compras/{ano}/{last_three_before_slash}/arquivos"
        r = requests.get(url_lista, timeout=30)
        if r.ok:
            payload = r.json() or []
            if isinstance(payload, dict):
                payload = payload.get("data") or payload.get("result") or payload.get("itens") or []
            if isinstance(payload, list) and payload:
                for idx, item in enumerate(payload, start=1):
                    if isinstance(item, str) and item.startswith("http"):
                        url_arquivo = item
                    elif isinstance(item, dict):
                        url_arquivo = item.get("url") or item.get("link") or ""
                        if not url_arquivo and item.get("id") is not None:
                            url_arquivo = (
                                f"https://pncp.gov.br/pncp-api/v1/orgaos/{start_id}/compras/{ano}/{last_three_before_slash}/arquivos/{item.get('id')}"
                            )
                    else:
                        url_arquivo = ""
                    if not url_arquivo:
                        continue
                    if not _is_allowed_download_url(url_arquivo, allowed_suffixes):
                        continue
                    if url_arquivo in urls_tentadas:
                        continue
                    urls_tentadas.add(url_arquivo)
                    _download_url(url_arquivo, idx)
    except Exception:
        pass

    max_files = int(os.environ.get("PNCP_MAX_FILES", "60") or "60")
    contador = 1
    consecutivas_falha = 0
    while contador <= max_files and consecutivas_falha < 8:
        url_arquivo = f"https://pncp.gov.br/pncp-api/v1/orgaos/{start_id}/compras/{ano}/{last_three_before_slash}/arquivos/{contador}"
        if url_arquivo not in urls_tentadas:
            ok = _download_url(url_arquivo, contador)
            if ok:
                consecutivas_falha = 0
            else:
                consecutivas_falha += 1
        else:
            consecutivas_falha = 0
        contador += 1
    extrair_arquivos_compactados(diretorio_edital)
    try:
        arquivos = [n for n in os.listdir(diretorio_edital) if os.path.isfile(os.path.join(diretorio_edital, n))]
    except Exception:
        arquivos = []
    logger.info(
        f"PNCP_DOC: compra_id={compra_id} pasta={diretorio_edital} arquivos={len(arquivos)} attempt={stats['attempt']} ok={stats['ok']} skip_domain={stats['skip_domain']} http_fail={stats['http_fail']} tiny={stats['tiny']} exc={stats['exc']}"
    )
    return diretorio_edital


def portalcp_buscar_editais(termos: List[str], intervalo_datas: List[str], municipio: int = 0) -> List[Dict[str, Any]]:
    base_url = "https://compras.api.portaldecompraspublicas.com.br/v2/licitacao/processos"
    resultados: List[Dict[str, Any]] = []
    intervalo_set = set(intervalo_datas)
    min_date_obj = _get_min_date(intervalo_datas)
    stats = {"found": 0, "skip_date": 0, "accepted": 0, "dup": 0}
    vistos: set[str] = set()
    for termo in termos:
        pagina = 1
        stop_term = False
        _log_details(f"PORTALCP: termo={termo}")
        while True:
            if stop_term:
                break
            params = {"objeto": termo, "municipio": municipio, "pagina": pagina}
            try:
                r = requests.get(base_url, headers=HEADERS, params=params, timeout=30)
                r.raise_for_status()
                data = r.json()
                processos = data.get("result", [])
                if not processos:
                    break
                for p in processos:
                    stats["found"] += 1
                    data_ref = p.get("dataHoraPublicacao") or p.get("dataHoraInicioPropostas") or ""
                    data_ref_fmt = ""
                    try:
                        dt = datetime.fromisoformat(str(data_ref).replace("Z", "+00:00"))
                        data_ref_fmt = dt.strftime("%d/%m/%Y")
                        if min_date_obj:
                            dt_naive = dt.replace(tzinfo=None)
                            if dt_naive < min_date_obj:
                                _log_details(f"PORTALCP: Early exit (Stop Search). Date {data_ref_fmt} < {min_date_obj.strftime('%d/%m/%Y')}")
                                stop_term = True
                                break
                    except Exception as e:
                        _log_details(f"PORTALCP: Early exit check failed: {e}")
                        data_ref_fmt = ""
                    if stop_term:
                        break
                    if data_ref_fmt and data_ref_fmt not in intervalo_set:
                        stats["skip_date"] += 1
                        _log_details(f"PORTALCP: skip_date termo={termo} data={data_ref_fmt} resumo={_clamp(p.get('resumo'))}")
                        continue
                    url_referencia = p.get("urlReferencia", "")
                    id_processo_itens = url_referencia.split("-")[-1]
                    codigo = str(p.get("codigoLicitacao") or "")
                    if codigo and codigo in vistos:
                        stats["dup"] += 1
                        continue
                    
                    resumo = p.get("resumo") or ""
                    indesejado, palavra = eh_item_indesejado(resumo)
                    if indesejado:
                        _log_details(f"PORTALCP: skip_indesejada termo={termo} motivo={palavra} resumo={_clamp(resumo)}")
                        continue

                    if codigo:
                        vistos.add(codigo)
                    stats["accepted"] += 1
                    if stats["accepted"] <= LOG_MAX_ITEMS:
                        _log_details(f"PORTALCP: ACCEPT termo={termo} data={data_ref_fmt or data_ref} uf={p.get('unidadeCompradora',{}).get('uf')} resumo={_clamp(p.get('resumo'))} codigo={codigo}")
                    resultados.append(
                        {
                            "fonte": "PortalComprasPublicas",
                            "tipo_busca": "fotovoltaico" if "foto" in termo.lower() or "solar" in termo.lower() else "iluminacao",
                            "termo_busca": termo,
                            "codigo_licitacao": p.get("codigoLicitacao"),
                            "numero_processo": p.get("numero"),
                            "titulo": p.get("resumo"),
                            "modalidade": p.get("tipoLicitacao", {}).get("tipoLicitacao"),
                            "data_abertura": data_ref_fmt or data_ref,
                            "status": p.get("status", {}).get("descricao"),
                            "municipio": p.get("unidadeCompradora", {}).get("cidade"),
                            "uf": p.get("unidadeCompradora", {}).get("uf"),
                            "orgao": p.get("razaoSocial"),
                            "link": f"https://www.portaldecompraspublicas.com.br/processos{url_referencia}",
                            "url_referencia_api": url_referencia,
                            "link_dados_itens": f"https://compras.api.portaldecompraspublicas.com.br/v2/licitacao/{id_processo_itens}/itens?filtro=&pagina=1",
                        }
                    )
                if stop_term:
                    break
                if not data.get("nextPage"):
                    break
                pagina += 1
                time.sleep(1)
            except Exception:
                break
    logger.info(f"PORTALCP: stats found={stats['found']} dup={stats['dup']} skip_date={stats['skip_date']} accepted={stats['accepted']}")
    return resultados


def portalcp_buscar_detalhes(edital: Dict[str, Any]) -> Dict[str, Any]:
    url_ref = edital.get("url_referencia_api")
    if not url_ref:
        return {}
    url_detalhes = f"https://compras.api.portaldecompraspublicas.com.br/v2/licitacao{url_ref}"
    try:
        r = requests.get(url_detalhes, headers=HEADERS, timeout=30)
        r.raise_for_status()
        data = r.json()
        return {
            "pregoeiro_operador": data.get("nomeOperador"),
            "autoridade_competente": data.get("nomeAutoridadeCompetente"),
            "modo_disputa": (data.get("modoDisputa") or {}).get("descricao"),
            "criterio_julgamento": (data.get("tipoJulgamento") or {}).get("descricao"),
            "data_fim_propostas": data.get("dataHoraFimPropostas"),
        }
    except Exception:
        return {}


def portalcp_baixar_documentos(codigo_licitacao: Any) -> str:
    pasta_edital = os.path.join(PASTA_DOCUMENTOS, f"portalcp_{codigo_licitacao}")
    os.makedirs(pasta_edital, exist_ok=True)
    allowed_suffixes = ["portaldecompraspublicas.com.br"]
    base_site = "https://www.portaldecompraspublicas.com.br"
    categorias = ["processo", "edital", "itens", "proposta", "publicacao"]
    stats = {"cats": 0, "docs": 0, "dl_ok": 0, "dl_fail": 0, "skip_domain": 0}
    for cat in categorias:
        try:
            stats["cats"] += 1
            url = f"https://compras.api.portaldecompraspublicas.com.br/v2/licitacao/{codigo_licitacao}/documentos/{cat}"
            r = requests.get(url, headers=HEADERS, timeout=30)
            if not r.ok:
                continue
            docs = r.json() or []
            if isinstance(docs, dict):
                docs = docs.get("result") or docs.get("data") or docs.get("itens") or []
            if not isinstance(docs, list):
                continue
            for d in docs:
                if not isinstance(d, dict):
                    continue
                stats["docs"] += 1
                url_download = d.get("url") or d.get("link") or ""
                if not url_download:
                    continue
                url_download = _normalize_url(url_download, base_site)
                if not _is_allowed_download_url(url_download, allowed_suffixes):
                    stats["skip_domain"] += 1
                    _log_details(f"PORTALCP_DOC: skip_domain url={url_download}")
                    continue
                nome_arquivo = (d.get("nome") or d.get("name") or "arquivo_sem_nome").replace("/", "_").replace("\\", "_").strip()
                # Removed extension check to allow all file types
                if "." not in nome_arquivo: # If no extension, try to guess
                    ext = mimetypes.guess_extension((d.get("contentType") or "").lower()) or ""
                    if ext and ext.startswith("."):
                        nome_arquivo = f"{nome_arquivo}{ext}"
                caminho_completo = os.path.join(pasta_edital, f"{cat}_{nome_arquivo}")
                if os.path.exists(caminho_completo):
                    continue
                doc_resp = requests.get(url_download, headers=HEADERS, timeout=60)
                if not doc_resp.ok:
                    stats["dl_fail"] += 1
                    continue
                with open(caminho_completo, "wb") as f:
                    f.write(doc_resp.content)
                stats["dl_ok"] += 1
                _log_details(f"PORTALCP_DOC: ok file={os.path.basename(caminho_completo)} bytes={len(doc_resp.content)}")
        except Exception:
            continue
    extrair_arquivos_compactados(pasta_edital)
    try:
        arquivos = [n for n in os.listdir(pasta_edital) if os.path.isfile(os.path.join(pasta_edital, n))]
    except Exception:
        arquivos = []
    logger.info(
        f"PORTALCP_DOC: codigo={codigo_licitacao} pasta={pasta_edital} arquivos={len(arquivos)} cats={stats['cats']} docs={stats['docs']} ok={stats['dl_ok']} fail={stats['dl_fail']} skip_domain={stats['skip_domain']}"
    )
    return pasta_edital


DOU_EXACT_DATE = _env("DOU_EXACT_DATE", "dia") or "dia"
DOU_JORNAL = _env("DOU_JORNAL", "do3") or "do3"

DOU_TERMS: List[Dict[str, str]] = [
    {"termo": "iluminação", "tipo": "iluminacao"},
    {"termo": "estádio", "tipo": "iluminacao"},
    {"termo": "estadio", "tipo": "iluminacao"},
    {"termo": "led", "tipo": "iluminacao"},
    {"termo": "refletor", "tipo": "iluminacao"},
    {"termo": "projetor", "tipo": "iluminacao"},
    {"termo": "luminotécnico", "tipo": "iluminacao"},
    {"termo": "luminotecnico", "tipo": "iluminacao"},
    {"termo": "luminária", "tipo": "iluminacao"},
    {"termo": "luminaria", "tipo": "iluminacao"},
    {"termo": "fotovoltaico", "tipo": "fotovoltaico"},
    {"termo": "solar", "tipo": "fotovoltaico"},
]

DOU_UFS_FV = {"pr", "sc", "es", "sp", "rs"}
DOU_ESTADOS_FV = [
    "parana",
    "santa catarina",
    "espirito santo",
    "sao paulo",
    "rio grande do sul",
]


def _dou_match_uf_fv(texto: str) -> bool:
    if not texto:
        return False
    t_raw = str(texto)
    if re.search(r"/(PR|SC|ES|SP|RS)\b", t_raw):
        return True
    t = remover_acentos(t_raw.lower())
    return any(e in t for e in DOU_ESTADOS_FV)


def dou_listar_avisos(driver: Any, intervalo_datas: List[str], keywords: List[Any], limit: Optional[int] = None) -> List[Dict[str, Any]]:
    intervalo_set = set(intervalo_datas)
    min_date_obj = _get_min_date(intervalo_datas)
    encontrados: List[Dict[str, Any]] = []
    hoje_str = datetime.now().strftime("%d/%m/%Y")
    exact_date = DOU_EXACT_DATE if intervalo_set == {hoje_str} else "all"
    stats = {"candidatos": 0, "skip_tipo": 0, "skip_uf": 0, "skip_date": 0, "accepted": 0}
    for item in keywords:
        stop_term = False
        if isinstance(item, dict):
            termo = str(item.get("termo") or "").strip()
            tipo_sugerido = str(item.get("tipo") or "default").strip()
        else:
            termo = str(item or "").strip()
            tipo_sugerido = "default"
        if not termo:
            continue
        try:
            q = requests.utils.quote(termo)
            url = f"https://www.in.gov.br/consulta/-/buscar/dou?q={q}&s={requests.utils.quote(DOU_JORNAL)}&exactDate={requests.utils.quote(exact_date)}&sortType=0"
            _log_details(f"DOU: termo={termo} url={url}")
            driver.get(url)
            time.sleep(4)
            last_len = 0
            for _ in range(20):
                if stop_term:
                    break
                soup = BeautifulSoup(driver.page_source, "html.parser")
                candidatos = soup.find_all(["article", "div"], class_=re.compile(r"(resultado|result|card|item)", re.I))
                if not candidatos:
                    candidatos = soup.find_all("article")
                if len(candidatos) <= last_len:
                    break
                last_len = len(candidatos)
                try:
                    driver.execute_script("window.scrollTo(0, document.body.scrollHeight);")
                except Exception:
                    break
                time.sleep(2)
            soup = BeautifulSoup(driver.page_source, "html.parser")
            candidatos = soup.find_all(["article", "div"], class_=re.compile(r"(resultado|result|card|item)", re.I))
            if not candidatos:
                candidatos = soup.find_all("article")
            for el in candidatos:
                stats["candidatos"] += 1
                texto = " ".join(el.get_text(" ", strip=True).split())
                if not texto:
                    continue
                if not re.search(r"Aviso(s)? de Licita", texto, re.I):
                    stats["skip_tipo"] += 1
                    continue
                if tipo_sugerido == "fotovoltaico" and not _dou_match_uf_fv(texto):
                    stats["skip_uf"] += 1
                    _log_details(f"DOU: skip_uf termo={termo} texto={_clamp(texto,220)}")
                    continue
                datas = re.findall(r"\b(\d{2}/\d{2}/\d{4})\b", texto)
                if min_date_obj:
                    for d in datas:
                        try:
                            d_dt = datetime.strptime(d, "%d/%m/%Y")
                            if d_dt < min_date_obj:
                                _log_details(f"DOU: Early exit (Stop Search). Date {d} < {min_date_obj.strftime('%d/%m/%Y')}")
                                stop_term = True
                                break
                        except Exception as e:
                            _log_details(f"DOU: Early exit check failed for {d}: {e}")
                if stop_term:
                    break
                data_match = next((d for d in datas if d in intervalo_set), "")
                if not data_match:
                    stats["skip_date"] += 1
                    _log_details(f"DOU: skip_date termo={termo} datas={datas[:5]} texto={_clamp(texto,200)}")
                    continue
                a = el.find("a", href=True)
                href = a["href"] if a else ""
                if href and href.startswith("/"):
                    href = "https://www.in.gov.br" + href
                titulo = ""
                if a:
                    titulo = a.get_text(" ", strip=True)
                if not titulo:
                    titulo = texto[:160]
                
                # Filtro de palavras indesejadas para o DOU
                indesejado, palavra = eh_item_indesejado(f"{titulo} {texto}")
                if indesejado:
                    stats["skip_tipo"] += 1
                    _log_details(f"DOU: skip_indesejada termo={termo} motivo={palavra} titulo={_clamp(titulo)}")
                    continue

                valor = ""
                mvalor = re.search(r"R\$\s*[\d\.]+,\d{2}", texto)
                if mvalor:
                    valor = mvalor.group(0)
                orgao = ""
                morg = re.search(r"(?i)^(Seção\\s+\\d+\\s+)?(.+?)\\s+Edição", texto)
                if morg:
                    orgao = morg.group(2).strip()
                encontrados.append(
                    {
                        "fonte": "DOU",
                        "tipo_busca": inferir_tipo_busca(titulo, texto, tipo_sugerido),
                        "termo_busca": termo,
                        "titulo": titulo,
                        "orgao": orgao or "N/A",
                        "local": "N/A",
                        "valor": valor or "N/A",
                        "data": data_match,
                        "objeto": texto[:500],
                        "link": href or "",
                    }
                )
                stats["accepted"] += 1
                if stats["accepted"] <= LOG_MAX_ITEMS:
                    _log_details(f"DOU: ACCEPT termo={termo} data={data_match} titulo={_clamp(titulo)} link={href}")
                if limit is not None and len(encontrados) >= int(limit):
                    break
            if limit is not None and len(encontrados) >= int(limit):
                break
        except Exception:
            continue
    unique = {}
    for x in encontrados:
        k = x.get("link") or f"{x.get('titulo')}|{x.get('data')}|{x.get('orgao')}"
        unique[k] = x
    out = list(unique.values())
    if limit is not None:
        out = out[: max(0, int(limit))]
    logger.info(
        f"DOU: stats candidatos={stats['candidatos']} skip_tipo={stats['skip_tipo']} skip_uf={stats['skip_uf']} skip_date={stats['skip_date']} accepted={stats['accepted']} unique={len(out)}"
    )
    return out


def dou_obter_texto(driver: Any, link: str) -> str:
    if not link:
        return ""
    try:
        driver.get(link)
        time.sleep(3)
        soup = BeautifulSoup(driver.page_source, "html.parser")
        main = soup.find("article") or soup.find("main") or soup
        texto = main.get_text("\n", strip=True)
        texto = re.sub(r"\n{3,}", "\n\n", texto)
        return texto
    except Exception:
        return ""


def inferir_tipo_busca(titulo: str, objeto: str, tipo_sugerido: str) -> str:
    t = f"{titulo} {objeto}".lower()
    if any(k in t for k in ["fotovolta", "energia solar", "usina solar", "sistema fotovoltaico", "microger", "miniger"]):
        return "fotovoltaico"
    if any(k in t for k in ["cenica", "cênica", "monumento", "ponte", "rgb"]):
        return "cenica"
    if any(k in t for k in ["led", "refletor", "projetor", "luminaria", "luminária", "ilumina"]):
        return "iluminacao"
    return tipo_sugerido or "default"


def obter_threshold(tipo_busca: str) -> float:
    if tipo_busca == "fotovoltaico":
        return 1000000.0
    if tipo_busca == "cenica":
        return 50000.0
    return VALOR_MINIMO_RELEVANTE


def processar_fonte_pncp(driver: Any, intervalo_datas: List[str], limit: Optional[int] = None) -> Tuple[List[Tuple[Any, ...]], List[Dict[str, Any]]]:
    dados2: List[Tuple[Any, ...]] = []
    dados3: List[Dict[str, Any]] = []
    editais = pncp_listar_editais(driver, intervalo_datas, limit=limit)
    
    if not editais:
        logger.info("PNCP: Nenhum edital encontrado no intervalo.")
        return [], []

    import pandas as pd
    df_found = pd.DataFrame(editais)
    print("\n" + "="*150)
    print(f"🔍 PNCP: {len(editais)} Editais Encontrados (Pré-Filtro)")
    print("="*150)
    # Selecionar apenas colunas que existirem no DF
    cols = [c for c in ["termo_busca", "ultima_atualizacao", "local", "titulo", "link"] if c in df_found.columns]
    if not cols:
        cols = list(df_found.columns)
    df_visivel = df_found[cols]
    print(df_visivel.to_string(index=False))
    _registrar_tabela_de_log("PNCP Pré-Filtro", df_visivel.to_dict("records"))
    print("="*150 + "\n")

    # Carregar editais já processados da planilha master
    processados_links = carregar_editais_processados(excel_path)
    if processados_links:
        logger.info(f"PNCP: {len(processados_links)} editais já processados encontrados na planilha master.")
    
    processados = 0
    for e in editais:
        try:
            link = e.get("link", "")
            termo_busca = e.get("termo_busca") or e.get("busca") or termo_pesquisa
            titulo_edital = e.get("titulo", "")
            objeto_edital = e.get("objeto", "")
            tipo_busca = inferir_tipo_busca(titulo_edital, objeto_edital, e.get("tipo_busca", "default"))
            nome_registro = titulo_edital or objeto_edital or "N/A"
            local_inicial = e.get("local") or "N/A"
            if link in processados_links:
                registrar_status_edital("PNCP", nome_registro, local_inicial, tipo_busca, e.get("valor") or "N/A", False, "já processado", "", link)
                _log_details(f"PNCP: pular_processado link={link}")
                continue
            
            _log_details(f"PNCP: candidato termo={termo_busca} id={e.get('id_pncp')} data={e.get('ultima_atualizacao')} local={_clamp(local_inicial)} titulo={_clamp(titulo_edital)} link={link}")
            
            # CSV STAGE 1: FOUND
            # _print_csv(1, fonte="PNCP", data=e.get("ultima_atualizacao"), local=e.get("local"), titulo=e.get("titulo"), link=e.get("link"))
            
            # Removed strict fotovoltaico-only check
            # if tipo_busca != "fotovoltaico":
            #     continue
            motivo_relevancia = "Skipped Validation"
            valid = {"relevante": True, "motivo": "Skipped Validation"}
            if not SKIP_GPT_VALIDATION:
                valid = validar_relevancia_gpt5_nano(
                    fonte="PNCP",
                    titulo=e.get("titulo", ""),
                    objeto=e.get("objeto", ""),
                    orgao=e.get("orgao", ""),
                    valor="N/A",
                    link=e.get("link", ""),
                )
            if not valid.get("relevante", False):
                motivo_filtrado = valid.get("motivo", "Relevante")
                registrar_status_edital("PNCP", nome_registro, local_inicial, tipo_busca, e.get("valor") or "N/A", False, f"filtrado_relevancia({motivo_filtrado})", "", link)
                _log_details(f"PNCP: filtrado_relevancia termo={termo_busca} link={e.get('link')} motivo={motivo_filtrado}")
                registrar_filtro("PNCP", termo_busca, f"filtrado_relevancia({motivo_filtrado})", e.get("titulo"), e.get("link"))
                continue
            motivo_relevancia = valid.get("motivo", "Relevante")
            
            # CSV STAGE 2: PASSED FILTER
            _print_csv(2, fonte="PNCP", data=e.get("ultima_atualizacao"), local=e.get("local"), titulo=e.get("titulo"), link=e.get("link"), motivo=motivo_relevancia)

            detalhes = pncp_obter_detalhes(driver, e.get("link", ""))
            compra_id = detalhes.get("Id contratação PNCP") or e.get("id_pncp")
            ano = detalhes.get("ano_pncp")
            local = detalhes.get("Local") or e.get("local") or "N/A"
            valor = detalhes.get("Valor total estimado da compra") or "N/A"
            if tipo_busca == "fotovoltaico":
                uf = _uf_from_local(local)
                if not uf or uf not in UF_FV_ALLOWED:
                    registrar_status_edital("PNCP", nome_registro, local, tipo_busca, valor, False, "filtrado_uf_fv", "", e.get("link", ""))
                    _log_details(f"PNCP: filtrado_uf_fv termo={termo_busca} local={local} link={e.get('link')}")
                    registrar_filtro("PNCP", termo_busca, "filtrado_uf_fv", e.get("titulo"), e.get("link"), extra=f"local={_clamp(local)}")
                    continue
            
            if valor != "N/A":
                v_float = extrair_valor_float(valor)
                threshold = obter_threshold(tipo_busca)
                if v_float > 0 and v_float < threshold:
                    registrar_status_edital("PNCP", nome_registro, local, tipo_busca, valor, False, f"filtrado_valor(min={threshold})", "", e.get("link", ""))
                    _log_details(f"PNCP: filtrado_valor termo={termo_busca} valor={valor} min={threshold} link={e.get('link')}")
                    registrar_filtro("PNCP", termo_busca, f"filtrado_valor(min={threshold})", e.get("titulo"), e.get("link"))
                    continue
            data_fim = detalhes.get("Data fim de recebimento de propostas") or "N/A"
            orgao = detalhes.get("Órgão") or e.get("orgao") or "N/A"
            objeto = detalhes.get("Objeto") or e.get("objeto") or "N/A"
            pasta = ""
            if compra_id and ano:
                _log_details(f"PNCP: baixar_docs compra_id={compra_id} ano={ano} local={_clamp(local)}")
                pasta = pncp_baixar_arquivos(compra_id, int(ano), local)
            texto_docs = coletar_texto_documentos(pasta)
            if not texto_docs:
                texto_docs = f"TÍTULO: {e.get('titulo')}\nOBJETO: {objeto}\nDETALHES: {json.dumps(detalhes, ensure_ascii=False)}"
            if SKIP_GPT_EXTRACTION:
                dados_json = {"fonte": "PNCP", "link": e.get("link", ""), "objeto": objeto, "preco_total": valor, "vale_a_pena_participar": "Analisar Manualmente"}
            else:
                dados_json = extrair_informacoes_tecnicas_gpt5_mini("PNCP", tipo_busca, texto_docs, e.get("link", ""))
            
            # List files
            files_found = []
            if os.path.exists(pasta):
                for f in os.listdir(pasta):
                    if os.path.isfile(os.path.join(pasta, f)):
                        files_found.append(f)
            files_str = ", ".join(files_found) if files_found else "None"

            # CSV STAGE 3: AI INFO
            _print_csv(3, fonte="PNCP", data=e.get("ultima_atualizacao"), local=local, titulo=e.get("titulo"), link=e.get("link"), objeto=objeto, resumo_ia=dados_json.get("resumo_obra", "N/A"), vale_a_pena=dados_json.get("vale_a_pena_participar", "N/A"), files=files_str)
            
            dados2.append(
                (
                    orgao,
                    local,
                    dados_json.get("preco_total", valor),
                    data_fim,
                    e.get("link", ""),
                    "link_chat",
                    objeto,
                    dados_json.get("vale_a_pena_participar", "Analisar Manualmente"),
                    tipo_busca,
                    dados_json.get("fonte", "N/A"),
                )
            )
            dados3.append({"orgao": orgao, "localg": local if "/" in str(local) else f"{local}/NA", "linkedital": e.get("link", ""), "tipo_busca": tipo_busca, "dados_completos_json": dados_json, "data_fim_propostas": data_fim})
            registrar_status_edital(
                "PNCP",
                nome_registro,
                local,
                tipo_busca,
                dados_json.get("preco_total", valor),
                True,
                motivo_relevancia,
                files_str,
                e.get("link", ""),
            )
            processados += 1
            if PROCESS_LIMIT_PER_SOURCE > 0 and processados >= PROCESS_LIMIT_PER_SOURCE:
                logger.info(f"PNCP: process_limit atingido={PROCESS_LIMIT_PER_SOURCE}")
                break
        except Exception:
            logger.exception("Erro ao processar edital PNCP.")
    return dados2, dados3


def processar_fonte_portalcp(intervalo_datas: List[str], limit: Optional[int] = None) -> Tuple[List[Tuple[Any, ...]], List[Dict[str, Any]]]:
    dados2: List[Tuple[Any, ...]] = []
    dados3: List[Dict[str, Any]] = []
    termos = [
        "iluminação", "estádio", "estadio", "led", "refletor", "projetor", 
        "luminotécnico", "luminotecnico", "luminária", "luminaria", 
        "fotovoltaico", "energia solar", "solar", "usina solar",
    ]
    editais = portalcp_buscar_editais(termos, intervalo_datas)
    if limit is not None:
        editais = editais[: max(0, int(limit))]
    
    if not editais:
        logger.info("PortalComprasPublicas: Nenhum edital encontrado.")
        return [], []

    import pandas as pd
    df_found = pd.DataFrame(editais)
    print("\n" + "="*150)
    print(f"🔍 PortalComprasPublicas: {len(editais)} Editais Encontrados (Pré-Filtro)")
    print("="*150)
    cols = [c for c in ["termo_busca", "data_abertura", "uf", "municipio", "titulo", "link"] if c in df_found.columns]
    if not cols:
        cols = list(df_found.columns)
    df_visivel = df_found[cols]
    print(df_visivel.to_string(index=False))
    _registrar_tabela_de_log("PortalComprasPublicas Pré-Filtro", df_visivel.to_dict("records"))
    print("="*150 + "\n")

    # Carregar editais já processados da planilha master
    processados_links = carregar_editais_processados(excel_path)
    if processados_links:
        logger.info(f"PortalComprasPublicas: {len(processados_links)} editais já processados encontrados na planilha master.")
        
    processados = 0
    for e in editais:
        try:
            link = e.get("link", "")
            termo_busca = e.get("termo_busca") or "N/A"
            titulo_edital = e.get("titulo", "")
            tipo_busca = inferir_tipo_busca(titulo_edital, e.get("titulo", ""), e.get("tipo_busca", "default"))
            nome_registro = titulo_edital or "N/A"
            local_inicial = f"{e.get('municipio','N/A')}/{e.get('uf','N/A')}"
            if link in processados_links:
                registrar_status_edital("PortalComprasPublicas", nome_registro, local_inicial, tipo_busca, "N/A", False, "já processado", "", link)
                _log_details(f"PORTALCP: pular_processado link={link}")
                continue
                
            _log_details(f"PORTALCP: candidato termo={termo_busca} codigo={e.get('codigo_licitacao')} data={e.get('data_abertura')} local={local_inicial} titulo={_clamp(titulo_edital)} link={link}")
            
            # CSV STAGE 1: FOUND
            # _print_csv(1, fonte="PortalCP", data=e.get("data_abertura"), local=f"{e.get('municipio')}/{e.get('uf')}", titulo=e.get("titulo"), link=e.get("link"))
            
            # Removed strict fotovoltaico-only check
            # if tipo_busca != "fotovoltaico":
            #     continue
            if tipo_busca == "fotovoltaico":
                uf = str(e.get("uf") or "").upper()
                if not uf or uf not in UF_FV_ALLOWED:
                    registrar_status_edital("PortalComprasPublicas", nome_registro, local_inicial, tipo_busca, "N/A", False, "filtrado_uf_fv", "", link)
                    _log_details(f"PORTALCP: filtrado_uf_fv termo={termo_busca} uf={uf} link={e.get('link')}")
                    registrar_filtro("PortalCP", termo_busca, "filtrado_uf_fv", e.get("titulo"), link, extra=f"uf={uf}")
                    continue
            motivo_relevancia = "Skipped Validation"
            valid = {"relevante": True, "motivo": "Skipped Validation"}
            if not SKIP_GPT_VALIDATION:
                valid = validar_relevancia_gpt5_nano(
                    fonte="PortalComprasPublicas",
                    titulo=e.get("titulo", ""),
                    objeto=e.get("titulo", ""),
                    orgao=e.get("orgao", ""),
                    valor="N/A",
                    link=e.get("link", ""),
                )
                if not valid.get("relevante", False):
                    motivo_filtrado = valid.get("motivo", "Relevante")
                    registrar_status_edital("PortalComprasPublicas", nome_registro, local_inicial, tipo_busca, "N/A", False, f"filtrado_relevancia({motivo_filtrado})", "", link)
                    _log_details(f"PORTALCP: filtrado_relevancia termo={termo_busca} link={e.get('link')} motivo={motivo_filtrado}")
                    registrar_filtro("PortalCP", termo_busca, f"filtrado_relevancia({motivo_filtrado})", e.get("titulo"), link)
                    continue
                motivo_relevancia = valid.get("motivo", "Relevante")
            
            # CSV STAGE 2: PASSED FILTER
            _print_csv(2, fonte="PortalCP", data=e.get("data_abertura"), local=f"{e.get('municipio')}/{e.get('uf')}", titulo=e.get("titulo"), link=e.get("link"), motivo=motivo_relevancia)

            detalhes = portalcp_buscar_detalhes(e)
            _log_details(f"PORTALCP: baixar_docs codigo={e.get('codigo_licitacao')}")
            pasta = portalcp_baixar_documentos(e.get("codigo_licitacao"))
            texto_docs = coletar_texto_documentos(pasta)
            if not texto_docs:
                texto_docs = f"TÍTULO: {e.get('titulo')}\nDETALHES_API: {json.dumps(detalhes, ensure_ascii=False)}"
            if SKIP_GPT_EXTRACTION:
                dados_json = {"fonte": "PortalComprasPublicas", "link": e.get("link", ""), "objeto": e.get("titulo", "N/A"), "preco_total": "N/A", "vale_a_pena_participar": "Analisar Manualmente"}
            else:
                dados_json = extrair_informacoes_tecnicas_gpt5_mini("PortalComprasPublicas", tipo_busca, texto_docs, e.get("link", ""))
            
            # List files
            files_found = []
            if os.path.exists(pasta):
                for f in os.listdir(pasta):
                    if os.path.isfile(os.path.join(pasta, f)):
                        files_found.append(f)
            files_str = ", ".join(files_found) if files_found else "None"

            local = f"{e.get('municipio','N/A')}/{e.get('uf','NA')}"
            
            # CSV STAGE 3: AI INFO
            _print_csv(3, fonte="PortalCP", data=e.get("data_abertura"), local=local, titulo=e.get("titulo"), link=e.get("link"), objeto=e.get("titulo", "N/A"), resumo_ia=dados_json.get("resumo_obra", "N/A"), vale_a_pena=dados_json.get("vale_a_pena_participar", "N/A"), files=files_str)

            data_fim = detalhes.get("data_fim_propostas") or e.get("data_abertura") or "N/A"
            
            # Price filtering for PortalCP
            valor_api = detalhes.get("valor_total") or "N/A"
            if valor_api != "N/A":
                v_float = extrair_valor_float(valor_api)
                threshold = obter_threshold(tipo_busca)
                if v_float > 0 and v_float < threshold:
                    registrar_status_edital("PortalComprasPublicas", nome_registro, local_inicial, tipo_busca, valor_api, False, f"filtrado_valor(min={threshold})", "", link)
                    _log_details(f"PORTALCP: filtrado_valor termo={termo_busca} valor={valor_api} min={threshold} link={e.get('link')}")
                    registrar_filtro("PortalCP", termo_busca, f"filtrado_valor(min={threshold})", e.get("titulo"), link)
                    continue

            dados2.append(
                (
                    e.get("orgao", "N/A"),
                    local,
                    dados_json.get("preco_total", "N/A"),
                    data_fim,
                    e.get("link", ""),
                    "link_chat",
                    e.get("titulo", "N/A"),
                    dados_json.get("vale_a_pena_participar", "Analisar Manualmente"),
                    tipo_busca,
                    dados_json.get("fonte", "N/A"),
                )
            )
            dados3.append({"orgao": e.get("orgao", "N/A"), "localg": local, "linkedital": e.get("link", ""), "tipo_busca": tipo_busca, "dados_completos_json": dados_json, "data_fim_propostas": data_fim})
            registrar_status_edital(
                "PortalComprasPublicas",
                nome_registro,
                local,
                tipo_busca,
                dados_json.get("preco_total", valor_api),
                True,
                motivo_relevancia,
                files_str,
                e.get("link", ""),
            )
            processados += 1
            if PROCESS_LIMIT_PER_SOURCE > 0 and processados >= PROCESS_LIMIT_PER_SOURCE:
                logger.info(f"PORTALCP: process_limit atingido={PROCESS_LIMIT_PER_SOURCE}")
                break
        except Exception:
            logger.exception("Erro ao processar edital PortalComprasPublicas.")
    return dados2, dados3


def processar_fonte_dou(driver: Any, intervalo_datas: List[str], limit: Optional[int] = None) -> Tuple[List[Tuple[Any, ...]], List[Dict[str, Any]]]:
    dados2: List[Tuple[Any, ...]] = []
    dados3: List[Dict[str, Any]] = []
    avisos = dou_listar_avisos(driver, intervalo_datas, DOU_TERMS, limit=limit)
    
    if not avisos:
        logger.info("DOU: Nenhum aviso encontrado.")
        return [], []

    import pandas as pd
    df_found = pd.DataFrame(avisos)
    print("\n" + "="*150)
    print(f"🔍 DOU: {len(avisos)} Avisos Encontrados (Pré-Filtro)")
    print("="*150)
    cols = [c for c in ["termo_busca", "data", "orgao", "titulo", "link"] if c in df_found.columns]
    if not cols:
        cols = list(df_found.columns)
    df_visivel = df_found[cols]
    print(df_visivel.to_string(index=False))
    _registrar_tabela_de_log("DOU Pré-Filtro", df_visivel.to_dict("records"))
    print("="*150 + "\n")

    # Carregar editais já processados da planilha master
    processados_links = carregar_editais_processados(excel_path)
    if processados_links:
        logger.info(f"DOU: {len(processados_links)} editais já processados encontrados na planilha master.")
        
    processados = 0
    for a in avisos:
        try:
            link = a.get("link", "")
            termo_busca = a.get("termo_busca") or "N/A"
            titulo = a.get("titulo", "")
            objeto = a.get("objeto", "")
            tipo_busca = inferir_tipo_busca(titulo, objeto, a.get("tipo_busca", "default"))
            nome_registro = titulo or objeto or "N/A"
            local_inicial = a.get("local", "N/A")
            if link in processados_links:
                registrar_status_edital("DOU", nome_registro, local_inicial, tipo_busca, a.get("valor", "N/A"), False, "já processado", "", link)
                _log_details(f"DOU: pular_processado link={link}")
                continue
                
            orgao = a.get("orgao", "N/A")
            valor = a.get("valor", "N/A")
            
            if valor != "N/A":
                v_float = extrair_valor_float(valor)
                threshold = obter_threshold(tipo_busca)
                if v_float > 0 and v_float < threshold:
                    registrar_status_edital("DOU", nome_registro, local_inicial, tipo_busca, valor, False, f"filtrado_valor(min={threshold})", "", link)
                    _log_details(f"DOU: filtrado_valor termo={termo_busca} valor={valor} min={threshold} link={link}")
                    registrar_filtro("DOU", termo_busca, f"filtrado_valor(min={threshold})", titulo, link)
                    continue
            
            if tipo_busca == "fotovoltaico" and not _dou_match_uf_fv(objeto):
                registrar_status_edital("DOU", nome_registro, local_inicial, tipo_busca, valor, False, "filtrado_uf_fv", "", link)
                _log_details(f"DOU: filtrado_uf_fv termo={termo_busca} link={link}")
                registrar_filtro("DOU", termo_busca, "filtrado_uf_fv", titulo, link)
                continue
            
            motivo_relevancia = "Skipped Validation"
            valid = {"relevante": True, "motivo": "Skipped Validation"}
            if not SKIP_GPT_VALIDATION:
                valid = validar_relevancia_gpt5_nano("DOU", titulo, objeto, orgao, valor, link)
                if not valid.get("relevante", False):
                    motivo_filtrado = valid.get("motivo", "Relevante")
                    registrar_status_edital("DOU", nome_registro, local_inicial, tipo_busca, valor, False, f"filtrado_relevancia({motivo_filtrado})", "", link)
                    _log_details(f"DOU: filtrado_relevancia termo={termo_busca} link={link} motivo={motivo_filtrado}")
                    registrar_filtro("DOU", termo_busca, f"filtrado_relevancia({motivo_filtrado})", titulo, link)
                    continue
                motivo_relevancia = valid.get("motivo", "Relevante")
            
            # _print_csv(2, fonte="DOU", data=a.get("data"), local="N/A", titulo=titulo, link=link, motivo=motivo_relevancia)
            _log_details(f"DOU: candidato data={a.get('data')} tipo={tipo_busca} titulo={_clamp(titulo)} link={link}")

            texto = dou_obter_texto(driver, link)
            if not texto:
                texto = objeto
            if SKIP_GPT_EXTRACTION:
                dados_json = {"fonte": "DOU", "link": link, "objeto": titulo or objeto, "preco_total": valor, "vale_a_pena_participar": "Analisar Manualmente"}
            else:
                dados_json = extrair_informacoes_tecnicas_gpt5_mini("DOU", tipo_busca, texto, link)
            
            # CSV STAGE 3: AI INFO
            _print_csv(3, fonte="DOU", data=a.get("data"), local="N/A", titulo=titulo, link=link, objeto=objeto, resumo_ia=dados_json.get("resumo_obra", "N/A"), vale_a_pena=dados_json.get("vale_a_pena_participar", "N/A"), files="Text_Only")
            
            dados2.append((orgao, "N/A", dados_json.get("preco_total", valor), a.get("data", "N/A"), link, "link_chat", titulo, dados_json.get("vale_a_pena_participar", "Analisar Manualmente"), tipo_busca))
            dados3.append({"orgao": orgao, "localg": "N/A/NA", "linkedital": link, "tipo_busca": tipo_busca, "dados_completos_json": dados_json, "data_fim_propostas": a.get("data", "N/A")})
            registrar_status_edital(
                "DOU",
                nome_registro,
                local_inicial,
                tipo_busca,
                dados_json.get("preco_total", valor),
                True,
                motivo_relevancia,
                files_str,
                link,
            )
            processados += 1
            if PROCESS_LIMIT_PER_SOURCE > 0 and processados >= PROCESS_LIMIT_PER_SOURCE:
                logger.info(f"DOU: process_limit atingido={PROCESS_LIMIT_PER_SOURCE}")
                break
        except Exception:
            logger.exception("Erro ao processar aviso DOU.")
    return dados2, dados3


def _run_worker_pncp_dou(intervalo_datas: List[str], limit: int, run_pipeline: bool) -> Tuple[List[Tuple[Any, ...]], List[Dict[str, Any]], List[Dict[str, Any]]]:
    out_fd, out_path = tempfile.mkstemp(prefix="cityboymaster_worker_", suffix=".json")
    os.close(out_fd)
    try:
        env = os.environ.copy()
        env["WORKER_MODE"] = "PNCP_DOU"
        env["WORKER_OUT"] = out_path
        env["WORKER_LIMIT"] = str(int(limit))
        env["WORKER_PIPELINE"] = "1" if run_pipeline else "0"
        env["WORKER_INTERVALO"] = ",".join(intervalo_datas or [])
        
        print(f"DEBUG: Iniciando Worker PNCP/DOU com limit={limit}...")

        p = subprocess.run(
            [sys.executable, os.path.abspath(__file__)],
            cwd=os.path.dirname(os.path.abspath(__file__)),
            env=env,
            capture_output=False,
            timeout=60 * 45,
        )
        if p.returncode != 0:
            raise RuntimeError(f"Worker PNCP/DOU falhou rc={p.returncode}")
        with open(out_path, "r", encoding="utf-8") as f:
            payload = json.load(f) or {}
        dados2_raw = payload.get("dados2", []) or []
        dados3 = payload.get("dados3", []) or []
        dados_status = payload.get("status_logs", []) or []
        dados2 = [tuple(x) for x in dados2_raw if isinstance(x, list)]
        return dados2, dados3, dados_status
    finally:
        try:
            if os.path.exists(out_path):
                os.remove(out_path)
        except Exception:
            pass


def _flatten_for_xlsx(dados3_total: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    rows: List[Dict[str, Any]] = []
    for item in dados3_total:
        dados_json = item.get("dados_completos_json", {}) or {}
        fonte = dados_json.get("fonte", item.get("fonte", "N/A"))
        row = {
            "fonte": fonte,
            "etiqueta": "Aviso de Licitação" if str(fonte) == "DOU" else "",
            "orgao": item.get("orgao", "N/A"),
            "local": item.get("localg", "N/A"),
            "link_edital": item.get("linkedital", ""),
            "tipo_busca": item.get("tipo_busca", "default"),
            "data_fim_propostas": item.get("data_fim_propostas", "N/A"),
            "vale_a_pena_participar": dados_json.get("vale_a_pena_participar", "N/A"),
            "preco_total": dados_json.get("preco_total", "N/A"),
            "objeto": dados_json.get("objeto", "N/A"),
            "resumo_obra": dados_json.get("resumo_obra", "N/A"),
            "prazo_obra": dados_json.get("prazo_obra", "N/A"),
            "prazo_manutencao": dados_json.get("prazo_manutencao", "N/A"),
            "participacao_consorcio": dados_json.get("participacao_consorcio", "N/A"),
            "prazo_impugnacao": dados_json.get("prazo_impugnacao", "N/A"),
            "credenciamento": dados_json.get("credenciamento", "N/A"),
            "criterio_julgamento": dados_json.get("criterio_julgamento", "N/A"),
            "atestados_e_CRTs": dados_json.get("atestados_e_CRTs", "N/A"),
            "adequacao_rede": dados_json.get("adequacao_rede", "N/A"),
            "motivos_impugnacao": dados_json.get("motivos_impugnacao", "N/A"),
            "dados_json": json.dumps(dados_json, ensure_ascii=False),
        }
        rows.append(row)
    return rows


def exportar_xlsx_editais(dados3_total: List[Dict[str, Any]], intervalo_datas: List[str]) -> str:
    import pandas as pd

    os.makedirs(os.path.join(os.path.dirname(os.path.abspath(__file__)), "licitacoes_do_dia"), exist_ok=True)
    ref_ini = (intervalo_datas[0] if intervalo_datas else datetime.now().strftime("%d/%m/%Y")).replace("/", "-")
    ref_fim = (intervalo_datas[-1] if intervalo_datas else datetime.now().strftime("%d/%m/%Y")).replace("/", "-")
    nome = f"licitacoes_master_{ref_ini}_a_{ref_fim}.xlsx"
    caminho = os.path.join(os.path.dirname(os.path.abspath(__file__)), "licitacoes_do_dia", nome)
    df = pd.DataFrame(_flatten_for_xlsx(dados3_total))
    df.to_excel(caminho, index=False, engine="openpyxl")
    return caminho


def exportar_planilhas_editais() -> Optional[str]:
    if not EDITAIS_STATUS_LOGS:
        return None
    import pandas as pd

    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    caminho = os.path.join(EDITAIS_DIR, f"editais_{timestamp}.xlsx")
    summary_rows = []
    status_rows = []
    for log in EDITAIS_STATUS_LOGS:
        passou_label = "Sim" if log["passou"] else "Não"
        summary_rows.append({
            "Nome": log["nome"],
            "Lugar": log["lugar"],
            "Tipo de Busca": log["tipo_busca"],
            "Preço": log["preco"],
            "Fonte": log["fonte"],
            "Passou": passou_label,
        })
        status_rows.append({
            "Nome": log["nome"],
            "Passou": passou_label,
            "Motivo": log["motivo"],
            "Arquivos": log["arquivos"],
            "Fonte": log["fonte"],
            "Link": log["link"],
        })

    df_summary = pd.DataFrame(summary_rows)
    df_status = pd.DataFrame(status_rows)
    with pd.ExcelWriter(caminho, engine="openpyxl") as writer:
        df_summary.to_excel(writer, index=False, sheet_name="Resumo Básico")
        df_status.to_excel(writer, index=False, sheet_name="Status dos Editais")
    return caminho


def executar_testes_e_exportar_antes_schedule():
    intervalo_datas = _calcular_intervalo_datas()
    logger.info(f"Pré-schedule: intervalo de datas: {intervalo_datas}")
    testar_conexoes()

    per_source_limit: Optional[int] = STARTUP_LIMIT_PER_SOURCE if STARTUP_LIMIT_PER_SOURCE > 0 else None
    dados2_total: List[Tuple[Any, ...]] = []
    dados3_total: List[Dict[str, Any]] = []
    try:
        dados2_pncp_dou, dados3_pncp_dou, _ = _run_worker_pncp_dou(
            intervalo_datas,
            limit=per_source_limit or 50,
            run_pipeline=STARTUP_RUN_PIPELINE,
        )
        dados2_total.extend(dados2_pncp_dou)
        dados3_total.extend(dados3_pncp_dou)
        logger.info(f"Pré-schedule: PNCP/DOU coletados: {len(dados3_pncp_dou)}")
    except Exception:
        logger.exception("Pré-schedule: falha ao coletar PNCP/DOU (worker).")

    logger.info("Pré-schedule: iniciando etapa PortalComprasPublicas/XLSX...")

    try:
        dados2_portal, dados3_portal = processar_fonte_portalcp(intervalo_datas, limit=per_source_limit)
        dados2_total.extend(dados2_portal)
        dados3_total.extend(dados3_portal)
        logger.info(f"Pré-schedule: PortalComprasPublicas coletados: {len(dados3_portal)}")
    except Exception:
        logger.exception("Pré-schedule: falha na coleta PortalComprasPublicas.")

    if RUN_STARTUP_XLSX:
        try:
            xlsx_path = exportar_xlsx_editais(dados3_total, intervalo_datas)
            logger.info(f"Pré-schedule: XLSX gerado em: {xlsx_path}")
        except Exception:
            logger.exception("Pré-schedule: falha ao gerar XLSX.")
    logger.info(f"Pré-schedule: total de registros: {len(dados3_total)}")


def _worker_pncp_dou_main():
    intervalo = []
    _limpar_tabelas_de_log()
    _limpar_status_editais()
    if WORKER_INTERVALO:
        intervalo = [x.strip() for x in WORKER_INTERVALO.split(",") if x.strip()]
    if not intervalo:
        intervalo = _calcular_intervalo_datas()
    limit = WORKER_LIMIT
    run_pipeline = WORKER_PIPELINE
    out_path = WORKER_OUT
    if not out_path:
        raise RuntimeError("WORKER_OUT não informado.")
    driver = None
    try:
        driver = configurar_driver_headless()
        if run_pipeline:
            dados2_pncp, dados3_pncp = processar_fonte_pncp(driver, intervalo, limit=limit)
            dados2_dou, dados3_dou = processar_fonte_dou(driver, intervalo, limit=limit)
            dados2 = list(dados2_pncp) + list(dados2_dou)
            dados3 = list(dados3_pncp) + list(dados3_dou)
        else:
            dados2_pncp, dados3_pncp = processar_fonte_pncp(driver, intervalo, limit=limit)
            dou = dou_listar_avisos(driver, intervalo, DOU_TERMS, limit=limit)[:limit]
            dados2 = list(dados2_pncp)
            dados3 = list(dados3_pncp) + [
                {
                    "orgao": x.get("orgao", "N/A"),
                    "localg": "N/A/NA",
                    "linkedital": x.get("link", ""),
                    "tipo_busca": x.get("tipo_busca", "default"),
                    "dados_completos_json": {"fonte": "DOU", "objeto": x.get("objeto", "N/A"), "titulo": x.get("titulo", "N/A")},
                    "data_fim_propostas": x.get("data", "N/A"),
                }
                for x in dou
            ]
        payload = {"dados2": [list(t) for t in dados2], "dados3": dados3, "status_logs": EDITAIS_STATUS_LOGS}
        with open(out_path, "w", encoding="utf-8") as f:
            json.dump(payload, f, ensure_ascii=False)
    finally:
        if driver:
            try:
                driver.quit()
            except Exception:
                pass


def validar_amostra_50_por_fonte():
    intervalo_datas = _calcular_intervalo_datas()
    driver = None
    resultados: Dict[str, Any] = {"intervalo": intervalo_datas, "fontes": {}}
    try:
        driver = configurar_driver_headless()
        pncp = pncp_listar_editais(driver, intervalo_datas, limit=50)[:50]
        dou = dou_listar_avisos(driver, intervalo_datas, DOU_TERMS, limit=50)[:50]
    finally:
        if driver:
            try:
                driver.quit()
            except Exception:
                pass
    portal = portalcp_buscar_editais(["fotovoltaico", "energia solar", "iluminação esportiva", "refletor led"], intervalo_datas)[:50]

    def medir(items: List[Dict[str, Any]], fonte: str) -> Dict[str, Any]:
        total = len(items)
        relev = 0
        for it in items:
            titulo = it.get("titulo") or it.get("Edital") or ""
            objeto = it.get("objeto") or it.get("Objeto") or titulo
            if _validar_relevancia_heuristica(titulo, objeto):
                relev += 1
        return {"total": total, "relevantes_heuristica": relev}

    resultados["fontes"]["PNCP"] = medir(pncp, "PNCP")
    resultados["fontes"]["PortalComprasPublicas"] = medir(portal, "PortalComprasPublicas")
    resultados["fontes"]["DOU"] = medir(dou, "DOU")
    out_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "api_test_output_master.json")
    with open(out_path, "w", encoding="utf-8") as f:
        json.dump(resultados, f, ensure_ascii=False, indent=2)
    logger.info(f"Validação amostral gravada em: {out_path}")


def sua_tarefa(data_inicio=None, data_fim=None):
    try:
        _limpar_tabelas_de_log()
        _limpar_status_editais()
        print(f"DEBUG: Iniciando sua_tarefa com {data_inicio} ate {data_fim}")
        intervalo_datas = _calcular_intervalo_datas(data_inicio=data_inicio, data_fim=data_fim)
        print(f"DEBUG: Intervalo calculado: {intervalo_datas}")
        dry_run = _env("DRY_RUN", "0") == "1"
        export_xlsx = _env("EXPORT_XLSX", "0") == "1"
        per_source_limit: Optional[int] = STARTUP_LIMIT_PER_SOURCE if STARTUP_LIMIT_PER_SOURCE > 0 else None

        dados2_total: List[Tuple[Any, ...]] = []
        dados3_total: List[Dict[str, Any]] = []
        try:
            dados2_pncp_dou, dados3_pncp_dou, status_pncp_dou = _run_worker_pncp_dou(
                intervalo_datas,
                limit=per_source_limit or 50,
                run_pipeline=True,
            )
            dados2_total.extend(dados2_pncp_dou)
            dados3_total.extend(dados3_pncp_dou)
            EDITAIS_STATUS_LOGS.extend(status_pncp_dou)
        except Exception:
            logger.exception("Falha ao coletar PNCP/DOU (worker).")

        dados2_portal, dados3_portal = processar_fonte_portalcp(intervalo_datas, limit=per_source_limit)
        dados2_total.extend(dados2_portal)
        dados3_total.extend(dados3_portal)

        if export_xlsx:
            try:
                xlsx_path = exportar_xlsx_editais(dados3_total, intervalo_datas)
                logger.info(f"XLSX gerado em: {xlsx_path}")
            except Exception:
                logger.exception("Falha ao gerar XLSX.")

        if not dry_run:
            mensagem_fv, mensagem_ilum = formatar_mensagem_slack(dados2_total, intervalo_datas)
            if mensagem_fv:
                enviar_mensagem_slack(mensagem_fv, SLACK_CHANNEL_ID)
            if mensagem_ilum:
                enviar_mensagem_slack(mensagem_ilum, SLACK_CHANNEL_ID)
            adicionar_no_pipe(dados3_total)
        
        # Gerar tabela resumo ao final (estilo cityboy_v2) e mostrar visão geral em pandas
        gerar_tabela_resumo(dados3_total)
        imprimir_visao_geral_db(dados3_total)
        _exportar_planilha_de_logs()
        editais_path = exportar_planilhas_editais()
        if editais_path:
            logger.info(f"Planilha de editais exportada para: {editais_path}")
        
        logger.info(f"Processamento concluído. Total Slack: {len(dados2_total)} | Total Pipe: {len(dados3_total)}")
    except Exception:
        logger.exception("Erro inesperado na execução principal.")
        error_message = (
            "🚨 *Erro na execução do Robô de Licitações (cityboymaster)* 🚨\n\n"
            "Ocorreu um erro inesperado que impediu a conclusão da tarefa agendada.\n\n"
            "*Detalhes do Erro:*\n"
            f"```{traceback.format_exc()}```"
        )
        enviar_mensagem_slack(error_message, SLACK_ERROR_CHANNEL_ID)


def _schedule_times() -> List[str]:
    raw = os.environ.get("SCHEDULE_TIMES", "08:00")
    times = [t.strip() for t in raw.split(",") if t.strip()]
    ok = []
    for t in times:
        if re.match(r"^\d{2}:\d{2}$", t):
            ok.append(t)
    return ok or ["08:00"]


def iniciar_schedule():
    for t in _schedule_times():
        schedule.every().monday.at(t).do(sua_tarefa)
        schedule.every().tuesday.at(t).do(sua_tarefa)
        schedule.every().wednesday.at(t).do(sua_tarefa)
        schedule.every().thursday.at(t).do(sua_tarefa)
        schedule.every().friday.at(t).do(sua_tarefa)
    logger.info("Serviço de agendamento iniciado. Aguardando execuções...")
    while True:
        schedule.run_pending()
        time.sleep(1)


if __name__ == "__main__":
    if WORKER_MODE == "PNCP_DOU":
        _worker_pncp_dou_main()
        sys.exit(0)
    if TEST_API:
        testar_conexoes()
        sys.exit(0)
    if os.environ.get("RUN_VALIDATION", "0") == "1":
        validar_amostra_50_por_fonte()
        sys.exit(0)

    # --- EXECUÇÃO MANUAL PRIORITÁRIA ---
    if MANUAL_DATE_START:
        logger.info(f"🚀 MODO MANUAL ATIVADO (Variáveis no Topo): {MANUAL_DATE_START} até {MANUAL_DATE_END}")
        sua_tarefa(data_inicio=MANUAL_DATE_START, data_fim=MANUAL_DATE_END)
        logger.info("✅ MODO MANUAL CONCLUÍDO. Verificando agendamento...")
    # -----------------------------------

    if not ENABLE_SCHEDULE:
        if not MANUAL_DATE_START: # Só roda via ENV se não rodou via MANUAL
            di = os.environ.get("RUN_DI")
            df = os.environ.get("RUN_DF")
            sua_tarefa(data_inicio=di, data_fim=df)
    else:
        if RUN_STARTUP_TESTS and not MANUAL_DATE_START:
            executar_testes_e_exportar_antes_schedule()
            if STARTUP_ONLY:
                sys.exit(0)
        iniciar_schedule()
