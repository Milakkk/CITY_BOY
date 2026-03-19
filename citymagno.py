#!/usr/bin/env python3
"""
Cityboy API Fetcher v3 - Puxa licitações de 5 fontes via API e gera CSV.

Melhorias v3 (baseado no POP Licitações Tipo II - Silicon):
- Valor mínimo LED ajustado para R$500k (conforme ICP Silicon)
- Validação IA enriquecida: consórcio, qualif. técnica, prazo, specs, valor unitário
- Novas colunas CSV com análise aprofundada da IA
- PNCP: Search API com busca por keyword (igual ao frontend)
- ThreadPoolExecutor: todas as fontes e termos em paralelo
- Enriquecimento de valor PNCP em paralelo (15 workers)
- Filtros: contexto LED, valor mínimo por categoria
- Dedup melhorado (link + id_externo cross-source)

Uso:
    python cityboy_api_fetcher.py                            # ontem
    python cityboy_api_fetcher.py --de 10/02/2026 --ate 12/02/2026
    python cityboy_api_fetcher.py --rapido                   # sem enriquecer valor
    python cityboy_api_fetcher.py --sem-ia                   # sem validação IA
    python cityboy_api_fetcher.py --sem-filtro-valor          # sem filtro de valor mínimo
"""
import argparse
import csv
import html
import json
import os
import re
import subprocess
import sys
import tempfile
import time
import unicodedata
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime, timedelta
from threading import Lock
from typing import Any, Dict, List, Optional, Set, Tuple

import requests
from bs4 import BeautifulSoup

# Gemini via REST API (thread-safe, sem dependência de google-generativeai)

# ── Configuração ────────────────────────────────────────────────────────────

GEMINI_API_KEY = os.environ.get("CITYBOY_GEMINI_KEY", "").strip()
GEMINI_MODEL = "gemini-3-flash-preview"

PROMPT_VALIDACAO = """Você é um analista de licitações para pré-vendas da Silicon. A Silicon atua com:
1. ENERGIA SOLAR/FOTOVOLTAICA: implantação, execução, engenharia, usinas solares, sistemas fotovoltaicos, micro/minigeração.
2. ILUMINAÇÃO LED e EFICIÊNCIA ENERGÉTICA:
   - Esportiva: estádios, quadras, campos, ginásios, arenas, centros esportivos
   - Grandes áreas: portos, aeroportos, pátios industriais, terminais, estacionamentos, galpões, armazéns
   - Infraestrutura: viadutos, pontes, túneis, rodovias (grandes projetos)
   - Cênica/Arquitetural: fachadas, monumentos, praças, parques, RGB
   - Projetores/Refletores/Luminárias LED de alta potência, Projetos luminotécnicos

RELEVANTE (aprovar):
- Iluminação de estádios, arenas, quadras, ginásios, campos esportivos
- Iluminação de portos, terminais portuários, aeroportos, pátios industriais
- Iluminação de grandes áreas (estacionamentos, galpões, armazéns)
- Projetos luminotécnicos de grande porte
- Obras/reformas que incluam iluminação como componente relevante
- Energia solar/fotovoltaica (usinas, minigeração)
- Iluminação cênica, RGB, arquitetural

NÃO RELEVANTE (reprovar):
- Iluminação pública de ruas/vias (troca de luminárias em postes de rua)
- Manutenção preventiva/corretiva de IP sem valor expressivo
- Fornecimento avulso de lâmpadas/luminárias sem instalação
- Obras civis genéricas onde iluminação é item menor (pintura, hidráulica etc)

CRITÉRIOS DE ANÁLISE (baseados no ICP Silicon):
- Valor global: Solar ≥ R$1M, LED ≥ R$500K. Se valor menor, avaliar caso a caso.
- Valor unitário: verificar se valores unitários (por luminária ou kWp) parecem compatíveis com mercado.
- Qualificação técnica: identificar exigências técnicas (atestados, certificações, laudos). Se exigências são muito restritivas, verificar se permite consórcio (Art. 67 Lei 14.133).
- Prazo de execução: extrair prazo se mencionado.
- Especificações: verificar se menciona certificações, laudos ou specs específicas de produtos.
- Consórcio: verificar se permite participação em consórcio.

Retorne ESTRITAMENTE JSON com chaves:
- relevante (boolean): se está no escopo da Silicon
- categoria (string): fotovoltaico|iluminacao|cenica|outro
- motivo (string curta): razão da classificação
- consorcio (string): "sim", "nao" ou "nao_informado"
- qualificacao_tecnica (string curta): resumo das exigências técnicas, ou "nao_informado"
- prazo_execucao (string curta): prazo mencionado, ou "nao_informado"
- valor_unitario_obs (string curta): observação sobre valores unitários, ou "nao_informado"
- especificacoes_obs (string curta): certificações/laudos/specs exigidos, ou "nao_informado"

Fonte: {fonte}
Título: {titulo}
Objeto: {objeto}
Órgão: {orgao}
Valor (texto livre): {valor}
Link: {link}"""

HEADERS = {
    "Accept": "application/json",
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/125.0.0.0 Safari/537.36"
    ),
}

GENERIC_HEADERS = {
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
    "User-Agent": HEADERS["User-Agent"],
    "Accept-Language": "pt-BR,pt;q=0.9,en;q=0.8",
}

LICITANET_MAX_PAGES = 8
BLL_MAX_ITEMS = 40

# ─ Termos de busca por fonte ────────────────────────────────────────────────

PNCP_TERMOS = [
    # Solar
    {"termo": "fotovoltaico", "tipo": "fotovoltaico", "cor": "amarela"},
    {"termo": "energia solar", "tipo": "fotovoltaico", "cor": "amarela"},
    # Esportivo
    {"termo": "iluminação esportiva", "tipo": "iluminacao", "cor": "azul"},
    {"termo": "iluminação estádio", "tipo": "iluminacao", "cor": "azul"},
    {"termo": "iluminação quadra", "tipo": "iluminacao", "cor": "azul"},
    {"termo": "iluminação arena", "tipo": "iluminacao", "cor": "azul"},
    {"termo": "iluminação ginásio", "tipo": "iluminacao", "cor": "azul"},
    # Grandes áreas / infraestrutura
    {"termo": "iluminação porto", "tipo": "iluminacao", "cor": "azul"},
    {"termo": "iluminação portuária", "tipo": "iluminacao", "cor": "azul"},
    {"termo": "iluminação aeroporto", "tipo": "iluminacao", "cor": "azul"},
    {"termo": "iluminação pátio", "tipo": "iluminacao", "cor": "azul"},
    {"termo": "iluminação terminal", "tipo": "iluminacao", "cor": "azul"},
    {"termo": "iluminação galpão", "tipo": "iluminacao", "cor": "azul"},
    # Equipamentos
    {"termo": "projetor LED", "tipo": "iluminacao", "cor": "azul"},
    {"termo": "refletores LED", "tipo": "iluminacao", "cor": "azul"},
    {"termo": "luminária", "tipo": "iluminacao", "cor": "azul"},
    {"termo": "sistema de iluminação", "tipo": "iluminacao", "cor": "azul"},
    {"termo": "luminotécnico", "tipo": "iluminacao", "cor": "azul"},
    {"termo": "iluminação pública", "tipo": "iluminacao", "cor": "azul"},
    {"termo": "eficiência energética", "tipo": "iluminacao", "cor": "azul"},
    # Cênica
    {"termo": "iluminação cênica", "tipo": "cenica", "cor": "azul"},
    {"termo": "iluminação RGB", "tipo": "cenica", "cor": "azul"},
]

PORTAL_CP_TERMOS = [
    {"termo": "iluminação", "tipo": "iluminacao"},
    {"termo": "iluminação esportiva", "tipo": "iluminacao"},
    {"termo": "estádio", "tipo": "iluminacao"},
    {"termo": "led", "tipo": "iluminacao"},
    {"termo": "refletor", "tipo": "iluminacao"},
    {"termo": "projetor", "tipo": "iluminacao"},
    {"termo": "luminotécnico", "tipo": "iluminacao"},
    {"termo": "luminária", "tipo": "iluminacao"},
    {"termo": "iluminação pública", "tipo": "iluminacao"},
    {"termo": "eficiência energética", "tipo": "iluminacao"},
    {"termo": "porto iluminação", "tipo": "iluminacao"},
    {"termo": "aeroporto iluminação", "tipo": "iluminacao"},
    {"termo": "fotovoltaico", "tipo": "fotovoltaico"},
    {"termo": "energia solar", "tipo": "fotovoltaico"},
    {"termo": "solar", "tipo": "fotovoltaico"},
    {"termo": "usina solar", "tipo": "fotovoltaico"},
    {"termo": "iluminação cênica", "tipo": "cenica"},
]

QD_TERMOS = [
    {"termo": "fotovoltaico", "tipo": "fotovoltaico"},
    {"termo": "energia solar", "tipo": "fotovoltaico"},
    {"termo": "iluminação esportiva", "tipo": "iluminacao"},
    {"termo": "projetor LED", "tipo": "iluminacao"},
    {"termo": "refletores LED", "tipo": "iluminacao"},
    {"termo": "iluminação estádio", "tipo": "iluminacao"},
    {"termo": "iluminação quadra", "tipo": "iluminacao"},
    {"termo": "luminária", "tipo": "iluminacao"},
    {"termo": "sistema de iluminação", "tipo": "iluminacao"},
    {"termo": "luminotécnico", "tipo": "iluminacao"},
    {"termo": "iluminação pública", "tipo": "iluminacao"},
    {"termo": "eficiência energética", "tipo": "iluminacao"},
    {"termo": "iluminação porto", "tipo": "iluminacao"},
    {"termo": "iluminação aeroporto", "tipo": "iluminacao"},
    {"termo": "iluminação cênica", "tipo": "cenica"},
]

DOU_KEYWORDS = [
    {"kw": "iluminacao", "tipo": "iluminacao", "original": "iluminação"},
    {"kw": "estadio", "tipo": "iluminacao", "original": "estádio"},
    {"kw": "led", "tipo": "iluminacao", "original": "LED"},
    {"kw": "refletor", "tipo": "iluminacao", "original": "refletor"},
    {"kw": "projetor", "tipo": "iluminacao", "original": "projetor"},
    {"kw": "luminotecnico", "tipo": "iluminacao", "original": "luminotécnico"},
    {"kw": "luminaria", "tipo": "iluminacao", "original": "luminária"},
    {"kw": "fotovoltaico", "tipo": "fotovoltaico", "original": "fotovoltaico"},
    {"kw": "solar", "tipo": "fotovoltaico", "original": "solar"},
    {"kw": "eficiencia energetica", "tipo": "iluminacao", "original": "eficiência energética"},
    {"kw": "porto", "tipo": "iluminacao", "original": "porto"},
    {"kw": "portuario", "tipo": "iluminacao", "original": "portuário"},
    {"kw": "aeroporto", "tipo": "iluminacao", "original": "aeroporto"},
    {"kw": "terminal", "tipo": "iluminacao", "original": "terminal"},
    {"kw": "cenica", "tipo": "cenica", "original": "cênica"},
    {"kw": "rgb", "tipo": "cenica", "original": "RGB"},
]

# ─ Filtros ──────────────────────────────────────────────────────────────────

PALAVRAS_INDESEJADAS = [
    "hospital", "informática", "informatica", "som", "sonorização", "carnaval",
    "transito", "trânsito", "veiculo", "veículo", "ônibus", "onibus", "caminhão",
    "caminhao", "limpeza", "varrição", "varricao", "lixo", "resíduos", "residuos",
    "merenda", "escolar", "fardamento", "medicamento", "saúde", "saude",
    "clínica", "clinica", "odontológico", "odontologico", "médico", "medico",
    "festa", "festividade", "evento", "show", "palco", "banheiro quimico",
    "banheiro químico", "tenda", "barraca", "gerador", "treliça", "trelica",
    "camarim", "segurança desarmada", "segurança", "retro projetor", "retroprojetor",
    "bebedouro", "ar condicionado", "quadro branco", "notebook", "impressora",
    "sinalização", "sinalizacao",
]

LED_KEYWORDS = ["iluminacao", "luminaria", "led", "refletor", "projetor"]
UF_FV_ALLOWED = {"PR", "SC", "ES", "SP", "RS"}

VALOR_MINIMO = {"fotovoltaico": 1_000_000.0, "cenica": 50_000.0, "iluminacao": 500_000.0}
VALOR_MINIMO_DEFAULT = 50_000.0

CSV_COLUMNS = [
    "fonte", "tipo_busca", "termo_encontrado", "titulo", "orgao",
    "local_uf", "objeto", "valor", "data_publicacao", "data_fim_propostas",
    "link", "modalidade", "id_externo",
    "relevante_ia", "categoria_ia", "motivo_ia",
    "consorcio", "qualificacao_tecnica", "prazo_execucao",
    "valor_unitario_obs", "especificacoes_obs",
    "edital_fonte",
]

# Lock para print thread-safe
_print_lock = Lock()

def tprint(msg: str):
    with _print_lock:
        print(msg)

# ── Helpers ─────────────────────────────────────────────────────────────────

def remover_acentos(texto: str) -> str:
    return "".join(
        c for c in unicodedata.normalize("NFD", texto)
        if unicodedata.category(c) != "Mn"
    )

def eh_indesejado(texto: str) -> bool:
    if not texto:
        return False
    norm = remover_acentos(texto.lower())
    for p in PALAVRAS_INDESEJADAS:
        if remover_acentos(p.lower()) in norm:
            return True
    return False

def extrair_uf(texto: str) -> str:
    if not texto:
        return ""
    UFS = {
        "AC", "AL", "AP", "AM", "BA", "CE", "DF", "ES", "GO", "MA", "MT",
        "MS", "MG", "PA", "PB", "PR", "PE", "PI", "RJ", "RN", "RS", "RO",
        "RR", "SC", "SP", "SE", "TO",
    }
    m = re.search(r'/\s*([A-Z]{2})\b', texto)
    if m and m.group(1) in UFS:
        return m.group(1)
    m = re.search(r'\b([A-Z]{2})\b', texto)
    if m and m.group(1) in UFS:
        return m.group(1)
    return ""

def inferir_tipo_busca(titulo: str, objeto: str, tipo_sugerido: str) -> str:
    t = remover_acentos(f"{titulo} {objeto}".lower())
    if any(k in t for k in ["fotovolta", "energia solar", "usina solar",
                             "sistema fotovoltaico", "microger", "miniger"]):
        return "fotovoltaico"
    if any(k in t for k in ["cenica", "monumento", "ponte iluminada", "rgb"]):
        return "cenica"
    if any(k in t for k in ["led", "refletor", "projetor", "luminaria", "ilumina"]):
        return "iluminacao"
    return tipo_sugerido or "iluminacao"

def extrair_valor_float(valor_str: str) -> float:
    if not valor_str:
        return 0.0
    s = str(valor_str).replace("R$", "").strip()
    if "," in s:
        s = re.sub(r'\.(?=\d{3})', '', s)
        s = s.replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return 0.0

def extrair_valor_texto(texto: str) -> str:
    if not texto:
        return ""
    for pat in [r'R\$\s*([\d]+(?:\.[\d]{3})*,[\d]{2})',
                r'R\$\s*([\d]+(?:\.[\d]{3})*)']:
        m = re.search(pat, texto)
        if m:
            return f"R$ {m.group(1)}"
    return ""

def safe_get(url: str, params: dict = None, timeout: int = 30,
             retries: int = 2, **kwargs) -> Optional[requests.Response]:
    for attempt in range(retries + 1):
        try:
            r = requests.get(url, params=params, headers=HEADERS,
                             timeout=timeout, **kwargs)
            r.raise_for_status()
            return r
        except requests.RequestException as e:
            if attempt < retries:
                time.sleep(2 ** attempt)
                continue
            return None

def safe_str(val: Any) -> str:
    if val is None:
        return ""
    return str(val).strip()


def texto_relacionado_termos(texto: str) -> bool:
    if not texto:
        return False
    norm = remover_acentos(texto.lower())
    for kw in DOU_KEYWORDS:
        token = remover_acentos(kw["kw"].lower()).strip()
        if not token:
            continue
        if " " in token:
            if token in norm:
                return True
        else:
            if re.search(rf"\b{re.escape(token)}\b", norm):
                return True
    return False


def _parse_date_flexible(texto: str, formatos: List[str]) -> Optional[datetime]:
    for fmt in formatos:
        try:
            return datetime.strptime(texto.strip(), fmt)
        except Exception:
            continue
    return None

def pncp_link_from_id(id_pncp: str) -> str:
    m = re.match(r'(\d+)-\d+-(\d+)/(\d+)', id_pncp)
    if m:
        # numero_controle_pncp format: CNPJ-TIPO-SEQUENCIAL/ANO
        # The edital route expects CNPJ/ANO/SEQUENCIAL.
        seq = str(int(m.group(2)))
        return f"https://pncp.gov.br/app/editais/{m.group(1)}/{m.group(3)}/{seq}"
    return ""


def _pncp_valor_from_consulta(id_pncp: str) -> str:
    m = re.match(r'(\d+)-\d+-(\d+)/(\d+)', safe_str(id_pncp))
    if not m:
        return ""
    cnpj, seq, ano = m.group(1), m.group(2), m.group(3)
    url = f"https://pncp.gov.br/api/consulta/v1/orgaos/{cnpj}/compras/{ano}/{int(seq)}"
    r = safe_get(url, timeout=30, retries=1)
    if not r:
        return ""
    try:
        data = r.json() or {}
    except Exception:
        return ""
    for k in ("valorTotalEstimado", "valorTotalHomologado"):
        v = data.get(k)
        if v is None:
            continue
        try:
            vf = float(v)
            if vf > 0:
                return f"{vf:.2f}"
        except Exception:
            continue
    return ""


# ── Download e extração de PDF ────────────────────────────────────────────

MAX_PDF_SIZE = 10 * 1024 * 1024  # 10 MB
MAX_EDITAL_CHARS = 8000  # chars para IA analisar


def _download_pdf_text(url: str, max_chars: int = MAX_EDITAL_CHARS) -> str:
    """Baixa PDF e extrai texto via pdftotext. Retorna texto ou ''."""
    try:
        resp = requests.get(url, headers=HEADERS, timeout=45, stream=True)
        resp.raise_for_status()

        # Verificar se é PDF: checar Content-Type, URL, Content-Disposition
        ct = resp.headers.get("Content-Type", "").lower()
        cd = resp.headers.get("Content-Disposition", "").lower()
        is_pdf = ("pdf" in ct or url.lower().endswith(".pdf")
                  or ".pdf" in cd or "octet-stream" in ct)
        if not is_pdf:
            return ""

        # Verificar tamanho
        cl = resp.headers.get("Content-Length")
        if cl and int(cl) > MAX_PDF_SIZE:
            return ""

        with tempfile.NamedTemporaryFile(suffix=".pdf", delete=True) as tmp:
            size = 0
            for chunk in resp.iter_content(chunk_size=8192):
                tmp.write(chunk)
                size += len(chunk)
                if size > MAX_PDF_SIZE:
                    return ""
            tmp.flush()

            # Verificar magic bytes (%PDF-)
            tmp.seek(0)
            magic = tmp.read(5)
            if magic != b"%PDF-":
                return ""
            tmp.seek(0)

            result = subprocess.run(
                ["pdftotext", "-layout", "-nopgbrk", tmp.name, "-"],
                capture_output=True, text=True, timeout=30,
            )
            if result.returncode == 0 and result.stdout:
                texto = result.stdout.strip()
                if len(texto) > 200:
                    return texto[:max_chars]
    except Exception:
        pass
    return ""


def _pncp_get_edital_pdf(cnpj: str, ano: str, seq: str) -> str:
    """Busca e baixa o PDF do edital via PNCP /arquivos endpoint."""
    url_arqs = (f"https://pncp.gov.br/api/pncp/v1/orgaos/{cnpj}"
                f"/compras/{ano}/{seq}/arquivos")
    resp = safe_get(url_arqs, timeout=15, retries=1)
    if not resp:
        return ""
    try:
        arquivos = resp.json()
        if not isinstance(arquivos, list) or not arquivos:
            return ""

        # Priorizar: arquivo com "edital" ou "termo" no título
        edital_url = ""
        first_url = ""
        for arq in arquivos:
            titulo_arq = safe_str(arq.get("titulo", "")).lower()
            url_arq = safe_str(arq.get("url", arq.get("uri", "")))
            if not url_arq:
                continue
            if not first_url:
                first_url = url_arq
            if any(k in titulo_arq for k in ["edital", "termo de referencia",
                                              "termo_de_referencia"]):
                edital_url = url_arq
                break

        target = edital_url or first_url
        if target:
            return _download_pdf_text(target)
    except Exception:
        pass
    return ""


def _pncp_get_itens_text(cnpj: str, ano: str, seq: str) -> str:
    """Busca itens da licitação PNCP (valores unitários, descrições)."""
    url_itens = (f"https://pncp.gov.br/api/pncp/v1/orgaos/{cnpj}"
                 f"/compras/{ano}/{seq}/itens")
    resp = safe_get(url_itens, timeout=15, retries=1)
    if not resp:
        return ""
    try:
        itens = resp.json()
        if not isinstance(itens, list) or not itens:
            return ""
        partes = ["ITENS DA LICITAÇÃO:"]
        for it in itens[:30]:  # max 30 itens
            desc = safe_str(it.get("descricao", ""))
            vu = it.get("valorUnitarioEstimado", "")
            vt = it.get("valorTotal", "")
            qtd = it.get("quantidade", "")
            un = safe_str(it.get("unidadeMedida", ""))
            partes.append(f"- {desc} | Qtd: {qtd} {un} | Unit: R${vu} | Total: R${vt}")
        return "\n".join(partes)
    except Exception:
        pass
    return ""


def _portal_cp_get_edital_pdf(link: str) -> str:
    """Busca PDF do edital na página do Portal de Compras Públicas."""
    try:
        resp = safe_get(link, timeout=20, retries=1)
        if not resp:
            return ""
        soup = BeautifulSoup(resp.text, "html.parser")
        # Procurar links de download de PDF
        for a in soup.find_all("a", href=True):
            href = a["href"]
            text = (a.get_text() or "").lower()
            if href.lower().endswith(".pdf") or "download" in href.lower():
                if any(k in text for k in ["edital", "documento", "anexo", "download"]) or \
                   href.lower().endswith(".pdf"):
                    if not href.startswith("http"):
                        href = f"https://www.portaldecompraspublicas.com.br{href}"
                    texto = _download_pdf_text(href)
                    if texto:
                        return texto
    except Exception:
        pass
    return ""


# ── Cross-reference PNCP (busca edital quando temos só aviso DOU/QD) ───────

def _pncp_search_edital(titulo: str, orgao: str, objeto: str) -> str:
    """Busca edital no PNCP Search API cruzando dados do DOU/QD/Portal CP.

    Extrai keywords do título/orgão/objeto e busca no PNCP. Se encontrar match,
    baixa o PDF via /arquivos endpoint.
    """
    # Montar query de busca extraindo palavras-chave
    # Limpar HTML e normalizar
    obj_clean = re.sub(r'<[^>]+>', '', objeto).strip()

    # Estratégia: montar queries cada vez mais curtas
    queries = []

    # Extrair nº do processo/licitação do objeto
    proc_match = re.search(r'(?:Processo|nº|N°)\s*(?:Administrativo\s*)?(?:nº\s*)?(\d[\d./\-]+)', obj_clean, re.I)
    if proc_match:
        queries.append(proc_match.group(1))

    # Extrair partes significativas do órgão
    orgao_parts = re.sub(r'Prefeituras?/Estado d[aeo]\s*', '', orgao)
    orgao_parts = re.sub(r'Comissão Permanente de Licitação', '', orgao_parts)
    orgao_parts = orgao_parts.strip().strip('/')

    # Query 1: palavras-chave do objeto + nome do órgão/município
    obj_keywords = []
    for word in obj_clean.split()[:30]:
        w = word.strip('.,;:()"\'-')
        if len(w) > 3 and w.lower() not in {
            'para', 'empresa', 'contratação', 'serviços', 'execução',
            'especializada', 'fornecimento', 'acordo', 'edital', 'anexos',
            'conforme', 'condições', 'deste', 'seus', 'objeto', 'público',
            'municipal', 'licitação', 'processo', 'tipo', 'menor', 'preço',
            'aberto', 'fechado', 'modo', 'disputa', 'torna',
        }:
            obj_keywords.append(w)
            if len(obj_keywords) >= 4:
                break

    if obj_keywords and orgao_parts:
        # Pegar município do órgão
        mun_match = re.search(r'(?:Município de |Municipal de )([\w\s]+)', orgao_parts)
        municipio = mun_match.group(1).strip() if mun_match else orgao_parts.split('/')[-1].strip()
        queries.append(f"{' '.join(obj_keywords[:3])} {municipio}")

    if not queries:
        return ""

    for q in queries[:2]:
        resp = safe_get("https://pncp.gov.br/api/search/", params={
            "q": q, "tipos_documento": "edital",
            "tam_pagina": 3, "pagina": 1, "ordenacao": "-data",
        }, timeout=15, retries=0)

        if not resp:
            continue

        try:
            data = resp.json()
            items = data.get("items", data if isinstance(data, list) else [])
            if not isinstance(items, list):
                continue

            for item in items[:3]:
                cnpj = item.get("orgao_cnpj", "")
                ano = item.get("ano", "")
                seq = item.get("numero_sequencial", "")
                if not (cnpj and ano and seq):
                    continue

                # Baixar PDF do edital
                pdf_text = _pncp_get_edital_pdf(cnpj, ano, seq)
                if pdf_text:
                    return pdf_text

                # Fallback: itens (valores unitários)
                itens_text = _pncp_get_itens_text(cnpj, ano, seq)
                if itens_text:
                    return itens_text
        except Exception:
            pass

    return ""


# ── Fonte 1: PNCP (Search API) ─ PARALELO POR TERMO ───────────────────────

def _fetch_pncp_termo(t: dict, data_ini: datetime, data_fim: datetime) -> List[dict]:
    """Worker: busca um único termo no PNCP Search API."""
    resultados = []
    base_url = "https://pncp.gov.br/api/search/"
    MAX_PAGES = 5
    pagina = 1
    skipped_date = 0

    while pagina <= MAX_PAGES:
        params = {
            "q": t["termo"], "tipos_documento": "edital",
            "status": "recebendo_proposta", "ordenacao": "-data",
            "tam_pagina": 500, "pagina": pagina,
        }
        r = safe_get(base_url, params=params, timeout=60)
        if not r:
            break
        try:
            data = r.json()
        except Exception:
            break

        items = data.get("items", [])
        if not items:
            break

        total = data.get("total", 0)
        if pagina == 1:
            tprint(f"  PNCP '{t['termo']}': {total} editais")

        stop_early = False
        for item in items:
            # ── Filtro de data (publicação no PNCP) ──
            dt_pub_raw = safe_str(item.get("data_publicacao_pncp", ""))[:10]
            if dt_pub_raw:
                try:
                    dt_pub_check = datetime.strptime(dt_pub_raw, "%Y-%m-%d")
                    # Resultados ordenados por -data: se passou do range, para
                    if dt_pub_check < data_ini:
                        stop_early = True
                        break
                    if dt_pub_check > data_fim:
                        skipped_date += 1
                        continue
                except ValueError:
                    pass

            id_pncp = safe_str(item.get("numero_controle_pncp", ""))
            titulo = safe_str(item.get("title", ""))
            descricao = safe_str(item.get("description", ""))
            texto_busca = f"{titulo} {descricao}"

            if eh_indesejado(texto_busca):
                continue

            if t.get("cor") == "azul":
                texto_norm = remover_acentos(texto_busca.lower())
                if not any(k in texto_norm for k in LED_KEYWORDS):
                    continue

            tipo = inferir_tipo_busca(titulo, descricao, t["tipo"])
            orgao = safe_str(item.get("orgao_nome", ""))
            unidade = safe_str(item.get("unidade_nome", ""))
            uf = safe_str(item.get("uf", ""))
            municipio = safe_str(item.get("municipio_nome", ""))
            local = f"{municipio}/{uf}" if municipio and uf else uf or municipio

            item_url = safe_str(item.get("item_url", ""))
            link_fallback = pncp_link_from_id(id_pncp)
            link_item = f"https://pncp.gov.br/app{item_url}" if item_url else ""
            # Some PNCP item_url values in /compras return 404 in the portal UI.
            # Prefer stable edital URL derived from numero_controle_pncp.
            link = link_fallback or link_item

            modalidade = safe_str(item.get("modalidade_licitacao_nome", ""))
            valor = safe_str(item.get("valor_global",
                    item.get("valor_total", item.get("valor_total_estimado", ""))))
            if not valor:
                valor = _pncp_valor_from_consulta(id_pncp)
            dt_fim = safe_str(item.get("data_encerramento_proposta",
                     item.get("data_fim_vigencia", "")))[:10]

            resultados.append({
                "fonte": "PNCP", "tipo_busca": tipo,
                "termo_encontrado": t["termo"],
                "titulo": (titulo or descricao)[:200],
                "orgao": orgao or unidade, "local_uf": local,
                "objeto": (descricao or titulo)[:500], "valor": valor,
                "data_publicacao": dt_pub_raw, "data_fim_propostas": dt_fim,
                "link": link, "modalidade": modalidade,
                "id_externo": id_pncp,
            })

        if stop_early or len(items) < 500:
            break
        pagina += 1
        time.sleep(0.2)

    if skipped_date:
        tprint(f"  PNCP '{t['termo']}': {skipped_date} ignorados (fora do período)")
    return resultados


def fetch_pncp(data_ini: datetime, data_fim: datetime) -> List[dict]:
    """PNCP Search API - termos em paralelo."""
    tprint("\n[PNCP] Buscando via Search API (paralelo)...")

    all_results = []
    with ThreadPoolExecutor(max_workers=5) as pool:
        futures = {pool.submit(_fetch_pncp_termo, t, data_ini, data_fim): t
                   for t in PNCP_TERMOS}
        for future in as_completed(futures):
            try:
                all_results.extend(future.result())
            except Exception as e:
                tprint(f"  [ERRO PNCP termo] {e}")

    # Dedup por id_externo (resultados de termos diferentes podem ser iguais)
    seen: Set[str] = set()
    deduped = []
    for r in all_results:
        key = r.get("id_externo", "")
        if key and key in seen:
            continue
        if key:
            seen.add(key)
        deduped.append(r)

    tprint(f"  [PNCP] {len(deduped)} relevantes (de {len(all_results)} brutos)")
    return deduped


# ── Fonte 2: Portal de Compras Públicas ─ PARALELO POR TERMO ──────────────

def _fetch_portal_termo(t: dict, data_ini: datetime, data_fim: datetime) -> List[dict]:
    """Worker: busca um único termo no Portal Compras Públicas."""
    resultados = []
    base_url = "https://compras.api.portaldecompraspublicas.com.br/v2/licitacao/processos"
    portal_headers = {
        **HEADERS,
        "Origin": "https://www.portaldecompraspublicas.com.br",
        "Referer": "https://www.portaldecompraspublicas.com.br/",
    }
    MAX_PAGES = 50  # API retorna 10/página, paginar até esgotar
    pagina = 1
    total_pages = None

    while pagina <= MAX_PAGES:
        params = {"objeto": t["termo"], "pagina": pagina}
        try:
            r = requests.get(base_url, headers=portal_headers,
                             params=params, timeout=45)
            r.raise_for_status()
            data = r.json()
        except Exception:
            break

        items = data.get("result", [])
        if not items:
            break

        if pagina == 1:
            total = data.get('total', '?')
            total_pages = data.get('pageCount', MAX_PAGES)
            tprint(f"  Portal '{t['termo']}': {total} total ({total_pages} páginas)")

        # Early exit: se items estão fora do período (mais antigos que data_ini)
        stop_early = False
        for item in items:
            resumo = safe_str(item.get("resumo", ""))
            if eh_indesejado(resumo):
                continue

            dt_pub_raw = safe_str(item.get("dataHoraPublicacao", ""))[:10]
            if dt_pub_raw:
                try:
                    dt_check = datetime.strptime(dt_pub_raw, "%Y-%m-%d")
                    if dt_check < data_ini:
                        stop_early = True
                        break
                    if dt_check > data_fim:
                        continue
                except ValueError:
                    pass

            status = item.get("status", {}) or {}
            if status.get("codigo") not in (1, 9):
                continue

            tipo = inferir_tipo_busca(resumo, "", t["tipo"])
            orgao = safe_str(item.get("razaoSocial", ""))
            unidade = item.get("unidadeCompradora", {}) or {}
            cidade = safe_str(unidade.get("cidade", ""))
            uf = safe_str(unidade.get("uf", ""))
            local = f"{cidade}/{uf}" if cidade and uf else uf or cidade

            url_ref = safe_str(item.get("urlReferencia", ""))
            link = f"https://www.portaldecompraspublicas.com.br{url_ref}" if url_ref else ""

            tipo_lic = item.get("tipoLicitacao", {}) or {}
            modalidade = safe_str(tipo_lic.get("tipoLicitacao",
                         tipo_lic.get("modalidadeLicitacao", "")))
            dt_fim_raw = safe_str(item.get("dataHoraFinalPropostas", ""))[:10]
            valor = safe_str(item.get("valorEstimado",
                             item.get("valorReferencia", "")))

            resultados.append({
                "fonte": "Portal Compras Públicas", "tipo_busca": tipo,
                "termo_encontrado": t["termo"],
                "titulo": resumo[:200], "orgao": orgao,
                "local_uf": local, "objeto": resumo[:500], "valor": valor,
                "data_publicacao": dt_pub_raw, "data_fim_propostas": dt_fim_raw,
                "link": link, "modalidade": modalidade,
                "id_externo": safe_str(item.get("codigoLicitacao", "")),
            })

        if stop_early or not data.get("nextPage"):
            break
        if total_pages and pagina >= total_pages:
            break
        pagina += 1
        time.sleep(0.3)

    return resultados


def fetch_portal_compras(data_ini: datetime, data_fim: datetime) -> List[dict]:
    """Portal Compras Públicas - termos em paralelo."""
    tprint("\n[Portal Compras Públicas] Buscando (paralelo)...")

    all_results = []
    with ThreadPoolExecutor(max_workers=5) as pool:
        futures = {pool.submit(_fetch_portal_termo, t, data_ini, data_fim): t
                   for t in PORTAL_CP_TERMOS}
        for future in as_completed(futures):
            try:
                all_results.extend(future.result())
            except Exception as e:
                tprint(f"  [ERRO Portal termo] {e}")

    # Dedup por id_externo
    seen: Set[str] = set()
    deduped = []
    for r in all_results:
        key = r.get("id_externo", "")
        if key and key in seen:
            continue
        if key:
            seen.add(key)
        deduped.append(r)

    tprint(f"  [Portal Compras] {len(deduped)} licitações relevantes")
    return deduped


# ── Fonte 3: DOU ────────────────────────────────────────────────────────────

def _match_dou(texto: str) -> List[dict]:
    if not texto:
        return []
    norm = remover_acentos(texto.lower())
    found = []
    seen_kw = set()
    for kw in DOU_KEYWORDS:
        if kw["kw"] in norm and kw["kw"] not in seen_kw:
            seen_kw.add(kw["kw"])
            found.append(kw)
    return found


DOU_TERMOS_BUSCA = [
    {"q": "iluminação estádio refletor LED luminária RGB cênico", "tipo": "iluminacao"},
    {"q": "fotovoltaico", "tipo": "fotovoltaico"},
    {"q": "energia solar usina", "tipo": "fotovoltaico"},
    {"q": "eficiência energética luminotécnico", "tipo": "iluminacao"},
]


def _fetch_dou_busca(termo: dict, data_ini: datetime, data_fim: datetime) -> List[dict]:
    """Worker: busca um termo no DOU via endpoint de busca (mais confiável)."""
    resultados = []
    base_url = "https://www.in.gov.br/consulta/-/buscar/dou"
    dt_de = data_ini.strftime("%d-%m-%Y")
    dt_ate = data_fim.strftime("%d-%m-%Y")
    PAGE_SIZE = 75
    MAX_RESULTS = 300
    start = 0

    while start < MAX_RESULTS:
        params = {
            "q": termo["q"], "s": "do3",
            "exactDate": "personalizado",
            "publishFrom": dt_de, "publishTo": dt_ate,
            "delta": PAGE_SIZE, "start": start,
            "sortType": 0,
        }
        r = safe_get(base_url, params=params, timeout=60)
        if not r:
            break

        try:
            json_data = None
            soup = BeautifulSoup(r.text, "html.parser")
            for script in soup.find_all("script"):
                txt = script.string or ""
                if "jsonArray" in txt or "resultados" in txt:
                    m = re.search(r'\[.*\]', txt, re.DOTALL)
                    if m:
                        try:
                            json_data = json.loads(m.group())
                        except Exception:
                            pass

            if not json_data:
                break

            if start == 0:
                tprint(f"  DOU '{termo['q'][:40]}': {len(json_data)} resultados")

            for entry in json_data:
                if not isinstance(entry, dict):
                    continue

                titulo = safe_str(entry.get("title", entry.get("titulo", "")))
                conteudo = safe_str(entry.get("content",
                            entry.get("conteudo", entry.get("ementa", ""))))
                tipo_materia = safe_str(entry.get("artType",
                               entry.get("tipoMateria", "")))
                texto_busca = f"{titulo} {conteudo}"

                texto_tipo = f"{titulo} {tipo_materia}".lower()
                if not any(x in texto_tipo for x in [
                    "aviso de licitação", "aviso de licitacao",
                    "pregão", "pregao", "concorrência", "concorrencia",
                    "dispensa", "chamada pública", "chamada publica",
                ]):
                    continue

                if eh_indesejado(texto_busca):
                    continue

                kw_matches = _match_dou(texto_busca)
                if not kw_matches:
                    continue

                orgao_dou = safe_str(entry.get("orgao",
                            entry.get("hierarchyStr",
                            entry.get("hierarchyList", ""))))
                url_id = safe_str(entry.get("urlTitle", entry.get("url", "")))
                link = (f"https://www.in.gov.br/web/dou/-/{url_id}"
                        if url_id and not url_id.startswith("http") else url_id)

                dt_pub = safe_str(entry.get("pubDate",
                         entry.get("displayDate", "")))
                if dt_pub and "/" in dt_pub:
                    try:
                        dt_pub = datetime.strptime(dt_pub, "%d/%m/%Y").strftime("%Y-%m-%d")
                    except ValueError:
                        pass

                valor = extrair_valor_texto(conteudo)
                first_match = kw_matches[0]
                tipo = inferir_tipo_busca(titulo, conteudo, first_match["tipo"])

                resultados.append({
                    "fonte": "DOU", "tipo_busca": tipo,
                    "termo_encontrado": first_match.get("original", first_match["kw"]),
                    "titulo": titulo[:200], "orgao": orgao_dou,
                    "local_uf": extrair_uf(f"{orgao_dou} {conteudo}"),
                    "objeto": conteudo[:500], "valor": valor,
                    "data_publicacao": dt_pub or data_ini.strftime("%Y-%m-%d"),
                    "data_fim_propostas": "",
                    "link": link,
                    "modalidade": tipo_materia or "Aviso de Licitação",
                    "id_externo": safe_str(entry.get("id",
                                  entry.get("classPK", ""))),
                })

            if len(json_data) < PAGE_SIZE:
                break
            start += PAGE_SIZE
            time.sleep(0.3)

        except Exception as e:
            tprint(f"  [ERRO DOU busca] {termo['q'][:30]}: {e}")
            break

    return resultados


def fetch_dou(data_ini: datetime, data_fim: datetime) -> List[dict]:
    """DOU seção 3 - busca por termos em paralelo."""
    tprint("\n[DOU] Buscando via endpoint de busca (paralelo)...")

    all_results = []
    with ThreadPoolExecutor(max_workers=4) as pool:
        futures = {pool.submit(_fetch_dou_busca, t, data_ini, data_fim): t
                   for t in DOU_TERMOS_BUSCA}
        for future in as_completed(futures):
            try:
                all_results.extend(future.result())
            except Exception as e:
                tprint(f"  [ERRO DOU] {e}")

    # Dedup por id_externo
    seen: Set[str] = set()
    deduped = []
    for r in all_results:
        key = r.get("id_externo", "")
        if key and key in seen:
            continue
        if key:
            seen.add(key)
        deduped.append(r)

    tprint(f"  [DOU] {len(deduped)} licitações relevantes (de {len(all_results)} brutos)")
    return deduped


# ── Fonte 4: Compras.gov.br ────────────────────────────────────────────────

COMPRAS_GOV_TERMOS = [
    {"termo": "fotovoltaico", "tipo": "fotovoltaico"},
    {"termo": "energia solar", "tipo": "fotovoltaico"},
    {"termo": "iluminação LED", "tipo": "iluminacao"},
    {"termo": "refletor LED", "tipo": "iluminacao"},
    {"termo": "luminária LED", "tipo": "iluminacao"},
    {"termo": "iluminação esportiva", "tipo": "iluminacao"},
]


def fetch_compras_gov(data_ini: datetime, data_fim: datetime) -> List[dict]:
    """Compras.gov.br API - busca por keyword com timeout curto (API instável)."""
    tprint("\n[Compras.gov.br] Buscando (keyword por termo)...")
    resultados = []
    base_url = "http://compras.dados.gov.br/licitacoes/v1/licitacoes.json"

    for t in COMPRAS_GOV_TERMOS:
        offset = 0
        while offset <= 500:
            params = {"objeto": t["termo"], "offset": offset}
            r = safe_get(base_url, params=params, timeout=15, retries=0)
            if not r:
                break
            try:
                data = r.json()
            except Exception:
                break

            items = (data.get("_embedded", {}).get("licitacoes", [])
                     if "_embedded" in data else data.get("resultado", []))
            if not items:
                break

            for item in items:
                objeto = safe_str(item.get("objeto", item.get("objeto_licitacao", "")))
                if not objeto:
                    continue

                dt_pub = safe_str(item.get("data_publicacao",
                         item.get("data_abertura_proposta", "")))[:10]
                if dt_pub:
                    try:
                        dt_check = datetime.strptime(dt_pub, "%Y-%m-%d")
                        if dt_check < data_ini or dt_check > data_fim:
                            continue
                    except ValueError:
                        pass

                if eh_indesejado(objeto):
                    continue

                tipo = inferir_tipo_busca(objeto, "", t["tipo"])
                orgao = safe_str(item.get("orgao", item.get("uasg_nome", "")))
                uasg = safe_str(item.get("uasg", item.get("numero_uasg", "")))
                num_aviso = safe_str(item.get("numero_aviso",
                            item.get("numero_licitacao", "")))
                link = safe_str(item.get("link", ""))
                if not link and uasg and num_aviso:
                    link = f"http://compras.dados.gov.br/licitacoes/doc/licitacao/{uasg}/{num_aviso}"

                resultados.append({
                    "fonte": "Compras.gov.br", "tipo_busca": tipo,
                    "termo_encontrado": t["termo"],
                    "titulo": objeto[:200], "orgao": orgao,
                    "local_uf": extrair_uf(orgao), "objeto": objeto[:500],
                    "valor": safe_str(item.get("valor", "")),
                    "data_publicacao": dt_pub,
                    "data_fim_propostas": safe_str(item.get("data_entrega_proposta", ""))[:10],
                    "link": link,
                    "modalidade": safe_str(item.get("modalidade_licitacao", item.get("modalidade", ""))),
                    "id_externo": f"UASG{uasg}-{num_aviso}" if uasg else "",
                })

            if len(items) < 500:
                break
            offset += len(items)
            time.sleep(0.3)

    tprint(f"  [Compras.gov] {len(resultados)} relevantes")
    return resultados


# ── Fonte 5: Querido Diário ─ PARALELO POR TERMO ──────────────────────────

def _fetch_qd_termo(t: dict, data_ini: datetime, data_fim: datetime) -> List[dict]:
    """Worker: busca um único termo no Querido Diário (com paginação)."""
    resultados = []
    base_url = "https://api.queridodiario.ok.org.br/gazettes"
    PAGE_SIZE = 100
    MAX_RESULTS = 500  # limite por segurança

    INDICADORES = [
        "licitacao", "pregao", "concorrencia", "tomada de preco",
        "aviso de edital", "chamada publica", "dispensa de licitacao",
    ]

    offset = 0
    total = None

    while offset < MAX_RESULTS:
        params = {
            "querystring": t["termo"],
            "published_since": data_ini.strftime("%Y-%m-%d"),
            "published_until": data_fim.strftime("%Y-%m-%d"),
            "size": PAGE_SIZE, "excerpt_size": 500, "number_of_excerpts": 5,
            "sort_by": "descending_date",
            "offset": offset,
        }

        r = safe_get(base_url, params=params, timeout=45)
        if not r:
            break
        try:
            data = r.json()
        except Exception:
            break

        items = data.get("gazettes", [])
        if not items:
            break

        if total is None:
            total = data.get("total_gazettes", len(items))
            tprint(f"  QD '{t['termo']}': {total} resultados")

        for item in items:
            excerpts = item.get("excerpts", [])
            if not excerpts:
                continue

            territory = safe_str(item.get("territory_name", ""))
            state = safe_str(item.get("state_code", ""))
            local = f"{territory}/{state}" if territory and state else state or territory

            termo_norm = remover_acentos(t["termo"].lower())
            melhor_excerpt = None
            for exc in excerpts:
                exc_norm = remover_acentos(exc.lower())
                if termo_norm not in exc_norm:
                    continue
                if not any(ind in exc_norm for ind in INDICADORES):
                    continue
                melhor_excerpt = exc
                break

            if not melhor_excerpt or eh_indesejado(melhor_excerpt):
                continue

            tipo = inferir_tipo_busca(melhor_excerpt, "", t["tipo"])
            gazette_url = safe_str(item.get("txt_url", item.get("url", "")))
            source_url = safe_str(item.get("source_text_url", ""))
            valor = extrair_valor_texto(melhor_excerpt)

            resultados.append({
                "fonte": "Querido Diário", "tipo_busca": tipo,
                "termo_encontrado": t["termo"],
                "titulo": f"Diário Oficial - {territory}" if territory else "Diário Oficial Municipal",
                "orgao": territory, "local_uf": local,
                "objeto": melhor_excerpt[:500], "valor": valor,
                "data_publicacao": safe_str(item.get("date", "")),
                "data_fim_propostas": "",
                "link": gazette_url or source_url, "modalidade": "",
                "id_externo": safe_str(item.get("edition", "")),
            })

        # Paginação: avançar offset
        offset += len(items)
        if total and offset >= total:
            break
        if len(items) < PAGE_SIZE:
            break
        time.sleep(0.3)

    return resultados


def fetch_querido_diario(data_ini: datetime, data_fim: datetime) -> List[dict]:
    """Querido Diário - termos em paralelo."""
    tprint("\n[Querido Diário] Buscando (paralelo)...")

    all_results = []
    with ThreadPoolExecutor(max_workers=5) as pool:
        futures = {pool.submit(_fetch_qd_termo, t, data_ini, data_fim): t
                   for t in QD_TERMOS}
        for future in as_completed(futures):
            try:
                all_results.extend(future.result())
            except Exception as e:
                tprint(f"  [ERRO QD] {e}")

    # Dedup por link
    seen: Set[str] = set()
    deduped = []
    for r in all_results:
        key = r.get("link", "")
        if key and key in seen:
            continue
        if key:
            seen.add(key)
        deduped.append(r)

    tprint(f"  [Querido Diário] {len(deduped)} licitações relevantes")
    return deduped


# ── Fonte 6: Licitanet ─────────────────────────────────────────────────────

def _extract_licitanet_page_data(page: str = "1", path: str = "sessao-publica") -> Optional[dict]:
    page = str(page or "1")
    url = f"https://licitanet.com.br/{path}" if page == "1" else f"https://licitanet.com.br/{path}?page={page}"
    resp = requests.get(url, headers=GENERIC_HEADERS, timeout=45)
    resp.raise_for_status()
    match = re.search(r'<div id="app"[^>]*data-page="([^"]+)"', resp.text)
    if not match:
        return None
    raw = html.unescape(match.group(1))
    return json.loads(raw)


def fetch_licitanet(data_ini: datetime, data_fim: datetime) -> List[dict]:
    """Licitanet - feed público de sessão pública paginado via Inertia."""
    tprint("\n[Licitanet] Buscando feed público (sessão pública)...")
    resultados: List[dict] = []

    for page in range(1, LICITANET_MAX_PAGES + 1):
        try:
            payload = _extract_licitanet_page_data(str(page), "sessao-publica")
        except Exception as e:
            tprint(f"  [ERRO Licitanet página {page}] {e}")
            break

        publications = (((payload or {}).get("props") or {}).get("publications") or {})
        items = publications.get("data", [])
        if not items:
            break

        if page == 1:
            meta = publications.get("meta", {}) or {}
            tprint(f"  Licitanet: {meta.get('total', '?')} processos públicos")

        stop_early = False
        for item in items:
            titulo = safe_str(item.get("description", ""))
            texto_busca = " ".join([
                safe_str(item.get("description", "")),
                safe_str(item.get("buyer", "")),
                safe_str(item.get("acquisition", "")),
                safe_str(item.get("disputeModeText", "")),
            ])
            if not texto_relacionado_termos(texto_busca):
                continue

            dt_pub = _parse_date_flexible(safe_str(item.get("datPublication", "")), ["%d/%m/%Y %H:%M:%S"])
            if dt_pub:
                if dt_pub < data_ini:
                    stop_early = True
                    break
                if dt_pub > data_fim:
                    continue

            notices = item.get("notices", []) or []
            edital_link = ""
            if notices:
                edital_link = safe_str(notices[0].get("link", ""))
            visitor_link = safe_str(item.get("visitorDisputeRoom", ""))
            link = edital_link or visitor_link or "https://licitanet.com.br/sessao-publica"

            tipo = inferir_tipo_busca(
                safe_str(item.get("description", "")),
                safe_str(item.get("acquisition", "")),
                "iluminacao",
            )
            local = f"{safe_str(item.get('city', ''))}/{safe_str(item.get('uf', ''))}".strip("/")
            dt_fim = _parse_date_flexible(safe_str(item.get("datStartSession", "")), ["%d/%m/%Y %H:%M:%S"])

            resultados.append({
                "fonte": "Licitanet",
                "tipo_busca": tipo,
                "termo_encontrado": "feed_publico",
                "titulo": titulo[:200],
                "orgao": safe_str(item.get("buyer", "")),
                "local_uf": local,
                "objeto": texto_busca[:500],
                "valor": "",
                "data_publicacao": dt_pub.strftime("%Y-%m-%d") if dt_pub else "",
                "data_fim_propostas": dt_fim.strftime("%Y-%m-%d") if dt_fim else "",
                "link": link,
                "modalidade": safe_str(item.get("disputeModeText", "")),
                "id_externo": f"LICITANET-{safe_str(item.get('identifier', ''))}",
                "document_links": json.dumps([safe_str(x.get("link", "")) for x in notices + (item.get("files", []) or []) if safe_str(x.get("link", ""))], ensure_ascii=False),
                "document_names": json.dumps([safe_str(x.get("name", "")) for x in notices + (item.get("files", []) or []) if safe_str(x.get("name", ""))], ensure_ascii=False),
                "required_documents": json.dumps(item.get("requestsClarification", []), ensure_ascii=False),
                "raw_portal_payload": json.dumps(item, ensure_ascii=False),
            })

        if stop_early:
            break
        time.sleep(0.2)

    tprint(f"  [Licitanet] {len(resultados)} licitações relevantes")
    return resultados


# ── Fonte 7: BLL ───────────────────────────────────────────────────────────

def _bll_fetch_detail(link: str) -> str:
    try:
        resp = requests.get(link, headers=GENERIC_HEADERS, timeout=30)
        resp.raise_for_status()
        soup = BeautifulSoup(resp.text, "html.parser")
        return " ".join(soup.get_text(" ", strip=True).split())
    except Exception:
        return ""


def _bll_fetch_json_table(action: str, param: str) -> List[dict]:
    try:
        encoded = requests.utils.quote(param, safe="")
        url = f"https://bllcompras.com/Process/{action}?param1={encoded}"
        resp = requests.get(url, headers={**GENERIC_HEADERS, "X-Requested-With": "XMLHttpRequest"}, timeout=30)
        resp.raise_for_status()
        data = resp.json() or {}
        html_table = safe_str(data.get("html", ""))
        if not html_table:
            return []
        soup = BeautifulSoup(html_table, "html.parser")
        rows = soup.select("table tr")
        if len(rows) < 2:
            return []
        headers = [remover_acentos(th.get_text(" ", strip=True).lower()) for th in rows[0].select("th")]
        parsed: List[dict] = []
        for tr in rows[1:]:
            cols = tr.select("td")
            if not cols:
                continue
            item = {}
            for idx, td in enumerate(cols):
                key = headers[idx] if idx < len(headers) else f"col_{idx}"
                item[key] = td.get_text(" ", strip=True)
                link_el = td.select_one("a[href]")
                if link_el:
                    item[f"{key}_link"] = link_el.get("href", "")
            parsed.append(item)
        return parsed
    except Exception:
        return []


def _bll_extract_detail(link: str) -> Dict[str, Any]:
    try:
        resp = requests.get(link, headers=GENERIC_HEADERS, timeout=30)
        resp.raise_for_status()
        soup = BeautifulSoup(resp.text, "html.parser")
        text = " ".join(soup.get_text(" ", strip=True).split())
        fields: Dict[str, Any] = {"detail_text": text}

        for label in soup.select("label"):
            name = remover_acentos(label.get_text(" ", strip=True).lower()).strip(" :")
            if not name:
                continue
            value = ""
            parent = label.parent
            if parent:
                control = parent.find(["input", "textarea", "select"])
                if control:
                    value = control.get("value", "") or control.get_text(" ", strip=True)
            if value:
                fields[name] = " ".join(value.split())

        files_param = ""
        docs_param = ""
        match = re.search(r"ProcessFiles', \['([^']+)'\]", resp.text)
        if match:
            files_param = match.group(1)
        match = re.search(r"ProcessDocuments', \['([^']+)'\]", resp.text)
        if match:
            docs_param = match.group(1)

        files = _bll_fetch_json_table("ProcessFiles", files_param) if files_param else []
        docs = _bll_fetch_json_table("ProcessDocuments", docs_param) if docs_param else []
        fields["files"] = files
        fields["documents"] = docs
        return fields
    except Exception:
        return {"detail_text": ""}


def fetch_bll(data_ini: datetime, data_fim: datetime) -> List[dict]:
    """BLL - busca pública da primeira janela de processos + filtro por detalhe."""
    tprint("\n[BLL] Buscando processos públicos...")
    resultados: List[dict] = []
    url = "https://bllcompras.com/Process/ProcessSearchPublic?param1=0"

    try:
        resp = requests.get(url, headers=GENERIC_HEADERS, timeout=45)
        resp.raise_for_status()
    except Exception as e:
        tprint(f"  [ERRO BLL] {e}")
        return resultados

    soup = BeautifulSoup(resp.text, "html.parser")
    rows = soup.select("#tableProcessDataBody tr")
    tprint(f"  BLL: {len(rows)} processos públicos na janela inicial")

    for tr in rows[:BLL_MAX_ITEMS]:
        tds = [td.get_text(" ", strip=True) for td in tr.select("td")]
        link_el = tr.select_one('a[href*="ProcessView"]')
        if len(tds) < 8 or not link_el:
            continue

        dt_pub = _parse_date_flexible(safe_str(tds[6]), ["%d/%m/%Y %H:%M"])
        if dt_pub:
            if dt_pub < data_ini:
                break
            if dt_pub > data_fim:
                continue

        detail_link = f"https://bllcompras.com{link_el['href']}"
        detail = _bll_extract_detail(detail_link)
        detail_text = safe_str(detail.get("detail_text", ""))
        if not detail_text or not texto_relacionado_termos(detail_text):
            continue

        tipo = inferir_tipo_busca(detail_text, detail_text, "iluminacao")
        resultados.append({
            "fonte": "BLL",
            "tipo_busca": tipo,
            "termo_encontrado": "processos_publicos",
            "titulo": safe_str(tds[2])[:200],
            "orgao": safe_str(tds[1]),
            "local_uf": extrair_uf(safe_str(tds[4])),
            "objeto": detail_text[:500],
            "valor": extrair_valor_texto(detail_text),
            "data_publicacao": dt_pub.strftime("%Y-%m-%d") if dt_pub else "",
            "data_fim_propostas": (
                _parse_date_flexible(safe_str(detail.get("fim rec. proposta", "")), ["%d/%m/%Y %H:%M"]).strftime("%Y-%m-%d")
                if safe_str(detail.get("fim rec. proposta", "")) else ""
            ),
            "link": detail_link,
            "modalidade": safe_str(tds[3]),
            "id_externo": detail_link.rsplit("=", 1)[-1],
            "document_links": json.dumps([
                item.get("col_2_link") or item.get("nome do arquivo_link") or ""
                for item in detail.get("files", [])
                if item.get("col_2_link") or item.get("nome do arquivo_link")
            ], ensure_ascii=False),
            "document_names": json.dumps([
                item.get("nome do arquivo", "") for item in detail.get("files", [])
            ], ensure_ascii=False),
            "required_documents": json.dumps(detail.get("documents", []), ensure_ascii=False),
            "raw_portal_payload": json.dumps(detail, ensure_ascii=False),
        })

    tprint(f"  [BLL] {len(resultados)} licitações relevantes")
    return resultados


# ── Enriquecimento PNCP (valor) ─ PARALELO ────────────────────────────────

def _enrich_single(r: dict) -> bool:
    """Worker: enriquece um resultado PNCP com valor + texto da API + PDF do edital."""
    id_pncp = r.get("id_externo", "")
    m = re.match(r'(\d+)-\d+-(\d+)/(\d+)', id_pncp)
    if not m:
        return False

    cnpj, seq, ano = m.group(1), str(int(m.group(2))), m.group(3)
    url = f"https://pncp.gov.br/api/consulta/v1/orgaos/{cnpj}/compras/{ano}/{seq}"

    resp = safe_get(url, timeout=15, retries=1)
    if not resp:
        return False

    try:
        data = resp.json()
        valor = data.get("valorTotalEstimado")
        if valor and float(valor) > 0:
            r["valor"] = str(valor)
        if not r["data_fim_propostas"]:
            dt_enc = safe_str(data.get("dataEncerramentoProposta", ""))[:10]
            if dt_enc:
                r["data_fim_propostas"] = dt_enc

        # Parte 1: texto da API (resumo)
        partes = []
        obj_compra = safe_str(data.get("objetoCompra", ""))
        if obj_compra:
            partes.append(obj_compra)
        info_comp = safe_str(data.get("informacaoComplementar", ""))
        if info_comp:
            partes.append(info_comp)
        modalidade = safe_str(data.get("modalidadeNome", ""))
        if modalidade:
            partes.append(f"Modalidade: {modalidade}")
        amparo = data.get("amparoLegal", {}) or {}
        amparo_desc = safe_str(amparo.get("descricao", ""))
        if amparo_desc:
            partes.append(f"Amparo: {amparo_desc}")

        api_text = "\n".join(partes) if partes else ""

        # Parte 2: baixar PDF do edital via /arquivos
        pdf_text = _pncp_get_edital_pdf(cnpj, ano, seq)

        # Parte 3: buscar itens (valores unitários)
        itens_text = _pncp_get_itens_text(cnpj, ano, seq)

        if pdf_text:
            combined = pdf_text
            if itens_text:
                combined = f"{pdf_text}\n\n{itens_text}"
            r["edital_texto"] = combined[:MAX_EDITAL_CHARS]
            r["edital_fonte"] = "PDF"
        elif api_text:
            combined = api_text
            if itens_text:
                combined = f"{api_text}\n\n{itens_text}"
            r["edital_texto"] = combined[:MAX_EDITAL_CHARS]
            r["edital_fonte"] = "API+itens" if itens_text else "API"

        return True
    except Exception:
        pass
    return False


def _fetch_page_text(r: dict) -> bool:
    """Worker: busca edital (PDF ou HTML) para fontes não-PNCP.

    Estratégia:
    1. Portal CP: buscar PDF na página
    2. Visitar link: se PDF direto, extrair; se HTML, procurar links de PDF
    3. Google Search (Vertex AI): buscar edital PDF no Google como fallback
    4. HTML do aviso como último recurso
    """
    link = r.get("link", "")
    if not link or r.get("edital_texto"):
        return False

    # Limpar HTML tags do objeto (DOU retorna com <span> de highlight)
    obj = r.get("objeto", "")
    if "<" in obj:
        r["objeto"] = re.sub(r'<[^>]+>', '', obj)

    try:
        # Portal CP: tentar buscar PDF do edital na página
        if "portaldecompraspublicas" in link:
            pdf_text = _portal_cp_get_edital_pdf(link)
            if pdf_text:
                r["edital_texto"] = pdf_text
                r["edital_fonte"] = "PDF"
                return True

        # Visitar link direto
        resp = safe_get(link, timeout=20, retries=1)
        html_fallback = ""

        if resp:
            ct = resp.headers.get("Content-Type", "").lower()

            # Se a resposta é PDF diretamente
            if "pdf" in ct:
                with tempfile.NamedTemporaryFile(suffix=".pdf", delete=True) as tmp:
                    tmp.write(resp.content)
                    tmp.flush()
                    result = subprocess.run(
                        ["pdftotext", "-layout", "-nopgbrk", tmp.name, "-"],
                        capture_output=True, text=True, timeout=30,
                    )
                    if result.returncode == 0 and result.stdout and len(result.stdout) > 200:
                        r["edital_texto"] = result.stdout[:MAX_EDITAL_CHARS]
                        r["edital_fonte"] = "PDF"
                        return True

            # HTML: extrair texto + procurar links de PDF
            if "html" in ct or "text" in ct:
                soup = BeautifulSoup(resp.text, "html.parser")

                # Tentar achar link de PDF na página
                for a in soup.find_all("a", href=True):
                    href = a["href"]
                    a_text = (a.get_text() or "").lower()
                    if href.lower().endswith(".pdf") and any(k in a_text for k in
                            ["edital", "documento", "anexo", "download", "pdf"]):
                        if not href.startswith("http"):
                            from urllib.parse import urljoin
                            href = urljoin(link, href)
                        pdf_text = _download_pdf_text(href)
                        if pdf_text:
                            r["edital_texto"] = pdf_text
                            r["edital_fonte"] = "PDF"
                            return True

                # Guardar texto HTML como fallback
                for tag in soup(["script", "style", "nav", "header", "footer"]):
                    tag.decompose()
                html_fallback = soup.get_text(separator="\n", strip=True)

        # Cross-reference PNCP: buscar edital no PNCP via Search API
        titulo = r.get("titulo", "")
        orgao = r.get("orgao", "")
        objeto = r.get("objeto", "")
        if titulo or orgao:
            pdf_text = _pncp_search_edital(titulo, orgao, objeto)
            if pdf_text:
                r["edital_texto"] = pdf_text
                r["edital_fonte"] = "PDF(PNCP)"
                return True

        # Fallback: extrair URLs do aviso (sites .gov.br, portais) e buscar edital
        aviso_text = html_fallback or objeto or ""
        site_urls = re.findall(
            r'(?:https?://|www\.)'
            r'[a-zA-Z0-9._~:/?#@!$&\'()*+,;=%-]+'
            r'\.(?:gov\.br|com\.br|org\.br)',
            aviso_text
        )
        for site_url in site_urls[:3]:
            if not site_url.startswith("http"):
                site_url = f"https://{site_url}"
            site_url = site_url.rstrip('.,;:)')
            # Pular links genéricos (facebook, twitter, whatsapp, etc)
            if any(x in site_url.lower() for x in [
                "facebook", "twitter", "whatsapp", "linkedin",
                "in.gov.br", "instagram", "youtube",
            ]):
                continue
            try:
                # Tentar /licitacoes ou URL principal
                for suffix in ["/licitacoes", ""]:
                    test_url = site_url.rstrip("/") + suffix
                    sresp = safe_get(test_url, timeout=15, retries=0)
                    if not sresp:
                        continue
                    ssoup = BeautifulSoup(sresp.text, "html.parser")
                    # Buscar links de PDF na página
                    for a in ssoup.find_all("a", href=True):
                        href = a["href"]
                        a_text = (a.get_text() or "").lower()
                        if (href.lower().endswith(".pdf") or
                            "abrir_arquivo" in href.lower() or
                            "download" in href.lower()):
                            if any(k in a_text for k in [
                                "edital", "concorr", "pregão", "pregao",
                            ]):
                                if not href.startswith("http"):
                                    from urllib.parse import urljoin
                                    href = urljoin(test_url, href)
                                ptxt = _download_pdf_text(href)
                                if ptxt:
                                    r["edital_texto"] = ptxt
                                    r["edital_fonte"] = "PDF(site)"
                                    return True
            except Exception:
                pass

        # Último recurso: texto HTML do aviso
        if html_fallback and len(html_fallback) > 200:
            r["edital_texto"] = html_fallback[:MAX_EDITAL_CHARS]
            r["edital_fonte"] = "HTML(aviso)"
            return True
    except Exception:
        pass
    return False


def enriquecer_editais(resultados: List[dict]) -> Tuple[int, int]:
    """Enriquece resultados com valor PNCP + PDF/texto dos editais."""
    pncp = [r for r in resultados if r["fonte"] == "PNCP"]
    outros = [r for r in resultados if r["fonte"] != "PNCP" and r.get("link")]

    enriched_pncp = 0
    enriched_page = 0

    # PNCP: valor + PDF do edital (10 threads - mais lento com download de PDF)
    if pncp:
        tprint(f"\n[Editais] Enriquecendo {len(pncp)} PNCP (valor + PDF edital)...")
        done = 0
        with ThreadPoolExecutor(max_workers=10) as pool:
            futures = {pool.submit(_enrich_single, r): r for r in pncp}
            for future in as_completed(futures):
                done += 1
                try:
                    if future.result():
                        enriched_pncp += 1
                except Exception:
                    pass
                if done % 50 == 0:
                    tprint(f"  {done}/{len(pncp)} PNCP processados")

        pdfs = sum(1 for r in pncp if r.get("edital_fonte") == "PDF")
        apis = sum(1 for r in pncp if r.get("edital_fonte", "").startswith("API"))
        tprint(f"  [PNCP] {enriched_pncp}/{len(pncp)} enriquecidos "
               f"({pdfs} PDF, {apis} API)")

    # Outras fontes: PDF ou HTML (5 threads)
    if outros:
        tprint(f"  [Editais] Buscando editais de {len(outros)} licitações "
               f"(outras fontes + Google Search)...")
        with ThreadPoolExecutor(max_workers=8) as pool:
            futures = {pool.submit(_fetch_page_text, r): r for r in outros}
            for future in as_completed(futures):
                try:
                    if future.result():
                        enriched_page += 1
                except Exception:
                    pass

        fontes_ed = {}
        for r in outros:
            ef = r.get("edital_fonte", "")
            if ef:
                fontes_ed[ef] = fontes_ed.get(ef, 0) + 1
        fontes_str = ", ".join(f"{v} {k}" for k, v in sorted(fontes_ed.items(),
                               key=lambda x: -x[1]))
        tprint(f"  [Outras] {enriched_page}/{len(outros)} com conteúdo "
               f"({fontes_str})")

    return enriched_pncp, enriched_page


# ── Dedup & Filtros ─────────────────────────────────────────────────────────

def dedup_e_filtrar(resultados: List[dict], filtrar_valor: bool = True) -> List[dict]:
    seen_links: Set[str] = set()
    seen_ids: Set[str] = set()
    filtrados = []
    stats = {"dup": 0, "uf": 0, "valor": 0}

    for r in resultados:
        link = r.get("link", "")
        id_ext = r.get("id_externo", "")

        if link and link in seen_links:
            stats["dup"] += 1
            continue
        if link:
            seen_links.add(link)

        if id_ext and id_ext in seen_ids:
            stats["dup"] += 1
            continue
        if id_ext:
            seen_ids.add(id_ext)

        tipo = r.get("tipo_busca", "")
        if tipo == "fotovoltaico":
            local = r.get("local_uf", "")
            uf = extrair_uf(local) if local else ""
            if uf and uf not in UF_FV_ALLOWED:
                stats["uf"] += 1
                continue

        if filtrar_valor:
            v = extrair_valor_float(r.get("valor", ""))
            if v > 0:
                threshold = VALOR_MINIMO.get(tipo, VALOR_MINIMO_DEFAULT)
                if v < threshold:
                    stats["valor"] += 1
                    continue

        filtrados.append(r)

    if any(stats.values()):
        print(f"\n[Filtros] {stats['dup']} duplicados, "
              f"{stats['uf']} removidos por UF, "
              f"{stats['valor']} removidos por valor mínimo")
    return filtrados


# ── Validação IA (Gemini REST API) ─ PARALELO ──────────────────────────────

GEMINI_API_URL = (
    f"https://generativelanguage.googleapis.com/v1beta/models/{GEMINI_MODEL}"
    f":generateContent?key={GEMINI_API_KEY}"
)

_ia_ok = None  # None = não testado, True/False após teste


def _init_gemini() -> bool:
    global _ia_ok
    if _ia_ok is not None:
        return _ia_ok
    if not GEMINI_API_KEY:
        tprint("  [IA] CITYBOY_GEMINI_KEY nao definida no ambiente.")
        _ia_ok = False
        return False
    try:
        payload = {
            "contents": [{"parts": [{"text": 'Retorne: {"ok": true}'}]}],
            "generationConfig": {"temperature": 0.1, "maxOutputTokens": 64},
        }
        r = requests.post(GEMINI_API_URL, json=payload, timeout=15)
        r.raise_for_status()
        _ia_ok = True
        return True
    except Exception as e:
        tprint(f"  [IA] Gemini indisponível: {e}")
        _ia_ok = False
        return False


def _gemini_call(prompt: str) -> Optional[str]:
    """Chama Gemini REST API. Retorna texto ou None."""
    payload = {
        "systemInstruction": {
            "parts": [{"text": "Responda apenas JSON válido, sem markdown, sem explicações."}]
        },
        "contents": [{"parts": [{"text": prompt}]}],
        "generationConfig": {
            "temperature": 0.1,
            "maxOutputTokens": 1024,
            "thinkingConfig": {"thinkingBudget": 0},
        },
    }
    r = requests.post(GEMINI_API_URL, json=payload, timeout=30)
    r.raise_for_status()
    data = r.json()
    candidates = data.get("candidates", [])
    if candidates:
        parts = candidates[0].get("content", {}).get("parts", [])
        if parts:
            return parts[0].get("text", "")
    return None


def _validar_single(r: dict) -> Optional[dict]:
    """Worker: valida um resultado com Gemini. Retorna dict com campos IA."""
    # Usar texto completo do edital se disponível
    texto_edital = r.get("edital_texto", "")
    objeto = r.get("objeto", "")
    if texto_edital:
        conteudo = texto_edital[:2000]
    else:
        conteudo = objeto[:400]

    prompt = PROMPT_VALIDACAO.format(
        fonte=r.get("fonte", ""),
        titulo=r.get("titulo", ""),
        objeto=conteudo,
        orgao=r.get("orgao", ""),
        valor=r.get("valor", ""),
        link=r.get("link", ""),
    )
    for attempt in range(3):
        try:
            text = _gemini_call(prompt)
            if not text:
                break
            text = text.strip()
            # Remove markdown code blocks if present
            if text.startswith("```"):
                text = text.split("\n", 1)[1].rsplit("```", 1)[0].strip()
            # Parse JSON
            try:
                parsed = json.loads(text)
            except json.JSONDecodeError:
                m_json = re.search(r'\{.*\}', text, re.DOTALL)
                if m_json:
                    parsed = json.loads(m_json.group())
                else:
                    continue

            if isinstance(parsed.get("relevante"), bool):
                r["relevante_ia"] = "SIM" if parsed["relevante"] else "NAO"
                r["categoria_ia"] = parsed.get("categoria", "")
                r["motivo_ia"] = parsed.get("motivo", "")
                r["consorcio"] = parsed.get("consorcio", "nao_informado")
                r["qualificacao_tecnica"] = parsed.get("qualificacao_tecnica", "nao_informado")
                r["prazo_execucao"] = parsed.get("prazo_execucao", "nao_informado")
                r["valor_unitario_obs"] = parsed.get("valor_unitario_obs", "nao_informado")
                r["especificacoes_obs"] = parsed.get("especificacoes_obs", "nao_informado")
                return r
        except requests.exceptions.HTTPError as e:
            if e.response and e.response.status_code == 429:
                time.sleep(2 ** attempt + 1)
                continue
            tprint(f"  [IA ERRO] HTTP {e.response.status_code if e.response else '?'}")
            break
        except Exception as e:
            if "429" in str(e):
                time.sleep(2 ** attempt + 1)
                continue
            break

    # Fallback: marca como relevante (não filtra se IA falhou)
    r["relevante_ia"] = "SIM"
    r["categoria_ia"] = r.get("tipo_busca", "")
    r["motivo_ia"] = "Fallback (IA indisponível)"
    r["consorcio"] = "nao_informado"
    r["qualificacao_tecnica"] = "nao_informado"
    r["prazo_execucao"] = "nao_informado"
    r["valor_unitario_obs"] = "nao_informado"
    r["especificacoes_obs"] = "nao_informado"
    return r


def validar_com_ia(resultados: List[dict]) -> List[dict]:
    """Valida todos os resultados com Gemini em paralelo. Remove irrelevantes."""
    if not _init_gemini():
        return resultados

    tprint(f"\n[IA] Validando {len(resultados)} licitações com Gemini ({GEMINI_MODEL})...")
    t0 = time.time()

    with ThreadPoolExecutor(max_workers=10) as pool:
        futures = {pool.submit(_validar_single, r): r for r in resultados}
        done = 0
        for future in as_completed(futures):
            done += 1
            try:
                future.result()
            except Exception:
                pass
            if done % 50 == 0:
                tprint(f"  {done}/{len(resultados)} validados...")

    # Contar e filtrar
    filtrados = [r for r in resultados if r.get("relevante_ia") == "SIM"]
    rejeitados = [r for r in resultados if r.get("relevante_ia") == "NAO"]
    elapsed = time.time() - t0
    tprint(f"  [IA] {len(filtrados)} relevantes, {len(rejeitados)} removidos ({elapsed:.0f}s)")

    # Debug: mostrar motivos de rejeição
    if rejeitados:
        tprint(f"\n  [IA Rejeitados]:")
        for r in rejeitados:
            titulo = r.get("titulo", "")[:40]
            motivo = r.get("motivo_ia", "")[:80]
            fonte = r.get("fonte", "")[:8]
            tprint(f"    [{fonte}] {titulo} -> {motivo}")

    return filtrados


# ── CSV ──────────────────────────────────────────────────────────────────────

def salvar_csv(resultados: List[dict], data_ini: datetime, data_fim: datetime) -> str:
    pasta = os.path.dirname(os.path.abspath(__file__))
    if data_ini.date() == data_fim.date():
        nome = f"licitacoes_api_{data_ini.strftime('%Y%m%d')}.csv"
    else:
        nome = f"licitacoes_api_{data_ini.strftime('%Y%m%d')}_{data_fim.strftime('%Y%m%d')}.csv"
    caminho = os.path.join(pasta, nome)

    with open(caminho, "w", newline="", encoding="utf-8-sig") as f:
        writer = csv.DictWriter(f, fieldnames=CSV_COLUMNS, delimiter=";")
        writer.writeheader()
        for r in resultados:
            writer.writerow({col: r.get(col, "") for col in CSV_COLUMNS})
    return caminho


# ── Main ─────────────────────────────────────────────────────────────────────

def parse_data(s: str) -> datetime:
    for fmt in ("%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y"):
        try:
            return datetime.strptime(s.strip(), fmt)
        except ValueError:
            continue
    raise ValueError(f"Data inválida: {s} (use DD/MM/YYYY)")


def main():
    parser = argparse.ArgumentParser(description="Cityboy API Fetcher v3")
    parser.add_argument("--de", dest="data_de", help="Data início (DD/MM/YYYY)")
    parser.add_argument("--ate", dest="data_ate", help="Data fim (DD/MM/YYYY)")
    parser.add_argument("--sem-filtro-valor", action="store_true")
    parser.add_argument("--rapido", action="store_true",
                        help="Pular enriquecimento de valor PNCP")
    parser.add_argument("--sem-ia", action="store_true",
                        help="Pular validação IA (Gemini)")
    args = parser.parse_args()

    if args.data_de:
        data_ini = parse_data(args.data_de)
    else:
        data_ini = datetime.now() - timedelta(days=1)
        data_ini = data_ini.replace(hour=0, minute=0, second=0, microsecond=0)

    data_fim = parse_data(args.data_ate) if args.data_ate else data_ini
    data_fim = data_fim.replace(hour=23, minute=59, second=59)

    print("=" * 70)
    print("  CITYBOY API FETCHER v3 (ThreadPool + POP Silicon)")
    print(f"  Período: {data_ini.strftime('%d/%m/%Y')} a {data_fim.strftime('%d/%m/%Y')}")
    vmin = "OFF" if args.sem_filtro_valor else (
        f"FV≥R$1M LED≥R$500K Cênica≥R$50K")
    print(f"  Valor mínimo: {vmin}")
    print(f"  Validação IA: {'OFF' if args.sem_ia else f'{GEMINI_MODEL} (análise POP)'}")
    print("=" * 70)

    t0 = time.time()

    # Todas as fontes em paralelo
    todos: List[dict] = []
    with ThreadPoolExecutor(max_workers=7) as pool:
        futures = {
            pool.submit(fetch_pncp, data_ini, data_fim): "PNCP",
            pool.submit(fetch_portal_compras, data_ini, data_fim): "Portal CP",
            pool.submit(fetch_dou, data_ini, data_fim): "DOU",
            pool.submit(fetch_compras_gov, data_ini, data_fim): "Compras.gov",
            pool.submit(fetch_querido_diario, data_ini, data_fim): "QD",
            pool.submit(fetch_licitanet, data_ini, data_fim): "Licitanet",
            pool.submit(fetch_bll, data_ini, data_fim): "BLL",
        }
        for future in as_completed(futures):
            nome = futures[future]
            try:
                todos.extend(future.result())
            except Exception as e:
                print(f"  [ERRO {nome}] {e}")

    t_fetch = time.time() - t0
    print(f"\n{'=' * 70}")
    print(f"  Total bruto: {len(todos)} licitações ({t_fetch:.0f}s)")

    # Enriquecer com valor PNCP + texto completo dos editais
    if not args.rapido:
        try:
            enriquecer_editais(todos)
        except Exception as e:
            print(f"  [ERRO enriquecimento] {e}")
    else:
        print("\n  [Editais] Enriquecimento pulado (--rapido)")

    # Dedup e filtros (antes da IA para reduzir chamadas)
    filtrados = dedup_e_filtrar(todos, filtrar_valor=not args.sem_filtro_valor)

    # Validação IA
    if not args.sem_ia:
        filtrados = validar_com_ia(filtrados)
    else:
        print("\n  [IA] Validação pulada (--sem-ia)")

    elapsed = time.time() - t0

    print(f"  Total final: {len(filtrados)} licitações")
    print(f"  Tempo total: {elapsed:.0f}s (busca: {t_fetch:.0f}s)")

    if filtrados:
        caminho = salvar_csv(filtrados, data_ini, data_fim)
        print(f"\n  CSV salvo em: {caminho}")

        por_fonte: Dict[str, int] = {}
        for r in filtrados:
            por_fonte[r["fonte"]] = por_fonte.get(r["fonte"], 0) + 1
        print("\n  Resumo por fonte:")
        for fonte, qtd in sorted(por_fonte.items()):
            print(f"    {fonte}: {qtd}")

        por_tipo: Dict[str, int] = {}
        for r in filtrados:
            por_tipo[r["tipo_busca"]] = por_tipo.get(r["tipo_busca"], 0) + 1
        print("\n  Resumo por tipo:")
        for tipo, qtd in sorted(por_tipo.items()):
            print(f"    {tipo}: {qtd}")

        com_valor = [(r, extrair_valor_float(r["valor"]))
                     for r in filtrados if extrair_valor_float(r["valor"]) > 0]
        if com_valor:
            com_valor.sort(key=lambda x: x[1], reverse=True)
            print(f"\n  Top {min(5, len(com_valor))} por valor:")
            for r, v in com_valor[:5]:
                print(f"    R$ {v:,.2f} - {r['titulo'][:60]} ({r['local_uf']})")
    else:
        print("\n  Nenhuma licitação encontrada.")

    print(f"\n{'=' * 70}")


if __name__ == "__main__":
    main()
