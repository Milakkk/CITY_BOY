#!/usr/bin/env python3
import argparse
import csv
import hashlib
import json
import os
import re
import time
import traceback
from collections import Counter
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime, timedelta
from typing import Any, Dict, List, Optional, Tuple

import openai
import requests

import citymagno as cityboy_core

try:
    import schedule
except Exception:
    schedule = None

try:
    from slack_sdk import WebClient
    from slack_sdk.errors import SlackApiError
except Exception:
    WebClient = None
    SlackApiError = Exception


def _sanitize_env_token(s: str) -> str:
    s = (s or "").strip()
    if (s.startswith("`") and s.endswith("`")) or (s.startswith('"') and s.endswith('"')) or (s.startswith("'") and s.endswith("'")):
        s = s[1:-1].strip()
    s = s.replace("`", "").strip()
    while s.startswith("="):
        s = s[1:].lstrip()
    return s


def _load_env_files() -> None:
    def _parse_env(content: str) -> Dict[str, str]:
        out: Dict[str, str] = {}
        for raw in content.splitlines():
            line = raw.strip()
            if not line or line.startswith("#") or "=" not in line:
                continue
            k, v = line.split("=", 1)
            out[k.strip()] = _sanitize_env_token(v.strip()).strip('"').strip("'")
        return out

    base = os.path.dirname(os.path.abspath(__file__))
    for p in [os.path.join(os.getcwd(), ".env"), os.path.join(base, ".env"), os.path.join(os.getcwd(), ".enc"), os.path.join(base, ".enc")]:
        try:
            if os.path.exists(p):
                with open(p, "r", encoding="utf-8-sig") as f:
                    for k, v in _parse_env(f.read()).items():
                        os.environ[k] = v
        except Exception:
            pass


_load_env_files()


def _env(k: str, d: str = "") -> str:
    return _sanitize_env_token(os.environ.get(k, d))


OPENAI_API_KEY = _env("OPENAI_API_KEY", "")
MODEL_TRIAGEM = _env("CITYBOY_MODEL_TRIAGEM", "gpt-4o-mini")
MODEL_SCORE = _env("CITYBOY_MODEL_SCORE", "gpt-4o-mini")
MODEL_FALLBACK = _env("CITYBOY_MODEL_FALLBACK", "gpt-4o-mini")
TRIAGEM_WORKERS = int(_env("CITYBOY_TRIAGEM_WORKERS", "10") or "10")
SCORE_WORKERS = int(_env("CITYBOY_SCORE_WORKERS", "8") or "8")
SCORE_MINIMO = float(_env("CITYBOY_SCORE_MINIMO", "60") or "60")
ESCOPO_MINIMO_IA1 = float(_env("CITYBOY_ESCOPO_MINIMO_IA1", "6") or "6")
ESCOPO_MINIMO_IA2 = float(_env("CITYBOY_ESCOPO_MINIMO_IA2", "6") or "6")
VALOR_MINIMO_SOLAR = float(_env("CITYBOY_VALOR_MINIMO_SOLAR", "1000000") or "1000000")
VALOR_MINIMO_ILUMINACAO = float(_env("CITYBOY_VALOR_MINIMO_ILUMINACAO", "500000") or "500000")
VALOR_MINIMO_CENICA = float(_env("CITYBOY_VALOR_MINIMO_CENICA", "50000") or "50000")

SLACK_BOT_TOKEN = _env("SLACK_BOT_TOKEN", "") or _env("slack_token", "")
SLACK_CHANNEL_ID = _env("SLACK_CHANNEL_ID", "") or _env("channel_id", "")
PIPEDRIVE_API_TOKEN = _env("PIPEDRIVE_API_TOKEN", "") or _env("API_KEY", "")
PIPEDRIVE_BASE_URL = _env("PIPEDRIVE_BASE_URL", "") or _env("BASE_URL", "https://api.pipedrive.com/v1")
PIPEDRIVE_LEAD_LABEL_AVISO_ID = _env("PIPEDRIVE_LEAD_LABEL_AVISO_ID", "")
IA_DEBUG = _env("CITYBOY_IA_DEBUG", "1") in {"1", "true", "True", "yes", "on"}

PESOS_SCORE = {"escopo_0_10": 0.20, "valor_0_10": 0.20, "tecnico_0_10": 0.40, "competitividade_0_10": 0.20}

SILICON_LIMITES = {
    "solar_inversor_kw": 400.0,
    "solar_modulos_kwp": 530.67,
    "solar_multiplo_kw": 370.0,
    "solar_solo_kwp": 424.27,
    "solar_telhado_kwp": 106.4,
    "solar_bateria_kwh": 5.0,
    "iluminacao_publica_pontos": 14019.0,
    "iluminacao_cenica_unidades": 1568.0,
    "iluminacao_esportiva_unidades": 1420.0,
    "spda_laudos": 1.0,
}

CSV_COLUMNS = [
    "motivo_desqualificacao_final", "fonte", "tipo_busca", "termo_encontrado", "titulo", "orgao", "local_uf", "objeto", "valor", "valor_raw", "valor_float", "price_threshold", "price_status", "aprovacao_tecnica", "aprovacao_financeira", "pendencia_comercial", "data_publicacao", "data_fim_propostas", "link", "link_alternativo", "modalidade", "id_externo", "edital_fonte", "relevante_ia_inicial", "categoria_ia_inicial", "escopo_inicial", "motivo_ia_inicial", "relevante_ia_final", "confianca_score", "faltou_documento", "faltou_valor", "score_total_edital", "score_escopo", "score_valor", "score_tecnico", "score_competitividade", "score_prazo", "score_risco", "resumo_pontuacao", "consorcio", "qualificacao_tecnica", "prazo_execucao", "valor_unitario_obs", "especificacoes_obs", "motivos_impugnacao"
]

PROMPT_TRIAGEM = """Retorne JSON: {{\"relevante\":bool,\"categoria\":\"fotovoltaico|iluminacao_esportiva|cenica|outro\",\"escopo_0_10\":0-10,\"motivo\":\"...\"}}.\nRegras adicionais:\n- Nao considerar relevante locacao de luminarias/projetores para eventos.\n- Cenica relevante apenas para monumentos, pontes, predios, fachadas, marcos arquitetonicos e espacos urbanos permanentes.\n- Cenica para festa, show, decoracao temporaria, carnaval, natal/evento sazonal: nao relevante.\nFonte:{fonte}\nTitulo:{titulo}\nObjeto:{objeto}\nOrgao:{orgao}\nValor:{valor}\nLink:{link}"""
PROMPT_SCORE = """Retorne JSON com consorcio,qualificacao_tecnica,prazo_execucao,valor_unitario_obs,especificacoes_obs,motivos_impugnacao,resumo.\nAvalie em texto livre usando este padrao da Silicon:\n- Escopo pesa 20%: aderencia real a fotovoltaico, iluminacao esportiva ou cenica permanente.\n- Valor pesa 20%: minimo solar R$1.000.000, iluminacao esportiva/LED R$500.000, cenica R$50.000.\n- Tecnico pesa 40%: exigencias de atestado tecnico, necessidade de CAT, clareza/complexidade das especificacoes, exigencia de equipe/capacidade operacional, qualificacao tecnica compativel, coerencia entre objeto e capacidade da empresa, nivel de documentacao exigida na habilitacao.\n- Competitividade pesa 20%: quanto mais competitivo melhor; licitacao municipal tende a ser menos competitiva que orgaos maiores; exigencia de CAT muito alta reduz competitividade.\n- Para iluminacao, destaque se a obra e majoritariamente luminarias/LED.\n- Para solar, quanto mais especificacao de equipamento, melhor tecnicamente.\nLimites tecnicos comprovados da Silicon: solar ate 400 kW inversor e 530,67 kWp modulos; multiplos sistemas ate 370 kW; iluminacao publica ate 14.019 pontos; cenica ate 1.568 projetores; esportiva ate 1.420 luminarias.\nFonte:{fonte}\nCategoria:{categoria}\nTitulo:{titulo}\nOrgao:{orgao}\nLocal:{local_uf}\nObjeto:{objeto}\nValor:{valor}\nModalidade:{modalidade}\nData fim:{data_fim_propostas}\nLink:{link}\nFonte doc:{edital_fonte}\nTexto:{texto_edital}"""


def parse_data(s: str) -> datetime:
    for fmt in ("%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y"):
        try:
            return datetime.strptime(s.strip(), fmt)
        except ValueError:
            pass
    raise ValueError(f"Data invalida: {s}")


def normalizar_dia(d: datetime) -> datetime:
    return d.replace(hour=0, minute=0, second=0, microsecond=0)


def fim_do_dia(d: datetime) -> datetime:
    return d.replace(hour=23, minute=59, second=59, microsecond=0)


def _safe_json_loads(s: str) -> Optional[dict]:
    try:
        return json.loads(s)
    except Exception:
        m = re.search(r"\{.*\}", s or "", re.DOTALL)
        if not m:
            return None
        try:
            return json.loads(m.group(0))
        except Exception:
            return None


def _to_score_0_10(v: Any) -> float:
    try:
        x = float(v)
    except Exception:
        x = 0.0
    return max(0.0, min(10.0, x))


def _categoria_normalizada(c: str) -> str:
    c2 = cityboy_core.remover_acentos(str(c or "").lower())
    if "foto" in c2 or c2 == "solar":
        return "fotovoltaico"
    if "cenic" in c2 or "rgb" in c2:
        return "cenica"
    if "ilumin" in c2 or "led" in c2:
        return "iluminacao_esportiva"
    return "outro"


def _threshold_categoria(c: str) -> float:
    c2 = _categoria_normalizada(c)
    if c2 == "fotovoltaico":
        return VALOR_MINIMO_SOLAR
    if c2 == "cenica":
        return VALOR_MINIMO_CENICA
    return VALOR_MINIMO_ILUMINACAO


def _texto_base_score(r: Dict[str, Any], texto_edital: str = "") -> str:
    return cityboy_core.remover_acentos(
        " ".join(
            [
                str(r.get("titulo", "") or ""),
                str(r.get("objeto", "") or ""),
                str(r.get("modalidade", "") or ""),
                str(r.get("orgao", "") or ""),
                texto_edital or "",
            ]
        ).lower()
    )


def _extrair_maior_numero_perto(texto: str, padroes: List[str]) -> float:
    maior = 0.0
    for padrao in padroes:
        for m in re.finditer(padrao, texto, re.IGNORECASE):
            trecho = m.group(1).replace(".", "").replace(",", ".")
            try:
                valor = float(trecho)
            except Exception:
                continue
            if valor > maior:
                maior = valor
    return maior


def _detectar_quantitativo_principal(cat: str, texto: str) -> Tuple[float, str]:
    if cat == "fotovoltaico":
        kwp = _extrair_maior_numero_perto(texto, [r"(\d+(?:[.,]\d+)?)\s*kwp", r"(\d+(?:[.,]\d+)?)\s*kw"])
        return kwp, "kWp/kW"
    if cat == "cenica":
        qtd = _extrair_maior_numero_perto(texto, [r"(\d{1,3}(?:[.\s]\d{3})*|\d+)\s*(?:unidades|projetores|refletores|luminarias)"])
        return qtd, "unidades"
    qtd = _extrair_maior_numero_perto(texto, [r"(\d{1,3}(?:[.\s]\d{3})*|\d+)\s*(?:pontos|luminarias|luminarias led|projetores|refletores)"])
    return qtd, "unidades"


def _score_luminarias_ratio(texto: str) -> Tuple[float, str]:
    luminarias = _extrair_maior_numero_perto(
        texto,
        [
            r"(\d{1,3}(?:[.\s]\d{3})*|\d+)\s*(?:luminarias led|luminarias|projetores|refletores)",
        ],
    )
    total_obra = _extrair_maior_numero_perto(
        texto,
        [
            r"total(?:\s+da\s+obra|\s+de\s+itens?)?[^\d]{0,20}(\d{1,3}(?:[.\s]\d{3})*|\d+)\s*(?:itens|unidades|pontos|luminarias)",
            r"(\d{1,3}(?:[.\s]\d{3})*|\d+)\s*(?:itens|unidades)\s+no\s+total",
        ],
    )
    if luminarias <= 0:
        return 0.0, "sem percentual de luminarias identificado"
    if total_obra <= 0 or total_obra < luminarias:
        total_obra = luminarias
    ratio = min(1.0, luminarias / total_obra) if total_obra > 0 else 0.0
    if ratio >= 0.95:
        return 1.5, f"obra praticamente 100% luminarias/LED ({ratio * 100:.0f}%)"
    if ratio >= 0.8:
        return 1.0, f"obra majoritariamente luminarias/LED ({ratio * 100:.0f}%)"
    if ratio >= 0.5:
        return 0.3, f"obra parcialmente focada em luminarias/LED ({ratio * 100:.0f}%)"
    return -0.7, f"luminarias representam parcela baixa da obra ({ratio * 100:.0f}%)"


def _score_escopo_padrao(r: Dict[str, Any], texto_edital: str) -> float:
    cat = _categoria_normalizada(r.get("categoria_ia_inicial", "outro"))
    txt = _texto_base_score(r, texto_edital)
    if cat == "outro":
        return 0.0

    score = 6.0
    if cat == "fotovoltaico":
        if any(k in txt for k in ["fotovolta", "energia solar", "usina solar", "minigeracao", "microgeracao"]):
            score += 2.0
        if any(k in txt for k in ["implantacao", "execucao", "fornecimento", "instalacao", "obra", "modernizacao"]):
            score += 1.0
    elif cat == "cenica":
        if any(k in txt for k in ["cenica", "rgb", "fachada", "monumento", "ponte", "marco arquitetonico"]):
            score += 2.0
        if any(k in txt for k in ["permanente", "revitalizacao", "iluminacao arquitetonica"]):
            score += 1.0
    else:
        if any(k in txt for k in ["iluminacao", "luminaria", "projetor", "refletor", "led"]):
            score += 1.5
        if any(k in txt for k in ["estadio", "arena", "quadra", "ginasio", "esportivo"]):
            score += 1.5
        elif "iluminacao publica" in txt:
            score += 1.0
        if any(k in txt for k in ["implantacao", "modernizacao", "execucao", "obra", "fornecimento"]):
            score += 0.5

    if any(k in txt for k in ["locacao", "decoracao temporaria", "evento", "show", "natal", "palco"]):
        score -= 4.0
    return _to_score_0_10(score)


def _score_valor_padrao(r: Dict[str, Any]) -> float:
    fonte = str(r.get("fonte", "")).upper()
    valor = float(r.get("valor_float", 0) or 0)
    if fonte == "DOU":
        return 5.0
    if valor <= 0:
        return 0.0
    piso = _threshold_categoria(r.get("categoria_ia_inicial", "outro"))
    if piso <= 0:
        return 5.0
    razao = valor / piso
    if razao >= 2.0:
        return 10.0
    if razao >= 1.5:
        return 9.0
    if razao >= 1.0:
        return 8.0
    if razao >= 0.75:
        return 6.0
    if razao >= 0.5:
        return 4.0
    if razao >= 0.25:
        return 2.0
    return 0.0


def _score_tecnico_padrao(r: Dict[str, Any], texto_edital: str) -> Tuple[float, str]:
    cat = _categoria_normalizada(r.get("categoria_ia_inicial", "outro"))
    txt = _texto_base_score(r, texto_edital)
    score = 3.0
    notas: List[str] = []

    has_atestado = "atestado" in txt or "capacidade tecnica" in txt
    has_cat = " cat " in f" {txt} " or "certidao de acervo tecnico" in txt
    has_cao = "cao" in txt or "acervo operacional" in txt
    has_operacional = any(k in txt for k in ["equipe tecnica", "capacidade operacional", "disponibilidade de equipamentos", "responsavel tecnico", "quadro tecnico"])
    has_vinculo = "vinculo" in txt or "comprovacao do profissional" in txt
    has_doc_habil = any(k in txt for k in ["habilitacao", "qualificacao tecnica", "crea", "cau", "art", "planilha", "cronograma", "bdi", "vistoria"])
    spec_hits = sum(1 for k in ["inversor", "modulo", "string box", "bateria", "projetor", "luminaria", "temperatura de cor", "fluxo luminoso", "eficiencia", "ip66", "dmx", "memorial descritivo"] if k in txt)

    if has_atestado:
        score += 1.5
        notas.append("exige atestado tecnico")
    if has_cat:
        score += 1.5
        notas.append("exige CAT")
    if has_cao:
        score += 0.5
        notas.append("exige CAO/acervo operacional")
    if has_operacional:
        score += 1.0
        notas.append("cobra equipe/capacidade operacional")
    if has_vinculo:
        score += 0.5
        notas.append("cobra vinculo do RT")
    if has_doc_habil:
        score += 1.0
        notas.append("habilitacao tecnica documentada")

    if cat == "fotovoltaico":
        if spec_hits >= 5:
            score += 2.0
            notas.append("solar com especificacao detalhada de equipamento")
        elif spec_hits >= 3:
            score += 1.0
            notas.append("solar com especificacao tecnica razoavel")
    elif cat == "cenica":
        if spec_hits >= 4:
            score += 1.5
            notas.append("cenica com especificacoes claras")
    else:
        if spec_hits >= 4:
            score += 1.0
            notas.append("iluminacao com especificacoes claras")
        bonus_luminarias, obs_luminarias = _score_luminarias_ratio(txt)
        score += bonus_luminarias
        if bonus_luminarias > 0:
            notas.append(obs_luminarias)
        elif bonus_luminarias < 0:
            notas.append(obs_luminarias)

    qtd_principal, unidade = _detectar_quantitativo_principal(cat, txt)
    limite = 0.0
    if cat == "fotovoltaico":
        limite = SILICON_LIMITES["solar_modulos_kwp"]
    elif cat == "cenica":
        limite = SILICON_LIMITES["iluminacao_cenica_unidades"]
    else:
        if "iluminacao publica" in txt:
            limite = SILICON_LIMITES["iluminacao_publica_pontos"]
        elif any(k in txt for k in ["estadio", "arena", "quadra", "ginasio", "esportivo"]):
            limite = SILICON_LIMITES["iluminacao_esportiva_unidades"]
        else:
            limite = SILICON_LIMITES["iluminacao_publica_pontos"]

    if qtd_principal > 0 and limite > 0:
        razao = qtd_principal / limite
        if razao <= 0.6:
            score += 1.5
            notas.append(f"quantitativo compativel com acervo Silicon ({qtd_principal:g} {unidade})")
        elif razao <= 1.0:
            score += 0.8
            notas.append(f"quantitativo no limite do acervo Silicon ({qtd_principal:g} {unidade})")
        elif razao <= 1.2:
            score -= 1.5
            notas.append(f"quantitativo um pouco acima do acervo Silicon ({qtd_principal:g} {unidade})")
        else:
            score -= 3.0
            notas.append(f"quantitativo acima da capacidade comprovada ({qtd_principal:g} {unidade})")

    return _to_score_0_10(score), "; ".join(notas[:4]) or "sem exigencias tecnicas claras"


def _score_competitividade_padrao(r: Dict[str, Any], texto_edital: str) -> Tuple[float, str]:
    txt = _texto_base_score(r, texto_edital)
    modalidade = cityboy_core.remover_acentos(str(r.get("modalidade", "") or "").lower())
    fonte = str(r.get("fonte", "")).upper()
    score = 5.0
    notas: List[str] = []

    if "pregao" in modalidade:
        score += 2.0
        notas.append("pregao tende a ser mais competitivo")
    elif "concorrencia" in modalidade:
        score -= 1.0
        notas.append("concorrencia tende a ser menos competitiva")
    elif any(k in modalidade for k in ["dispensa", "credenciamento"]):
        score += 0.5

    if any(k in txt for k in ["municipio de", "prefeitura", "municipal"]):
        score += 1.5
        notas.append("orgao municipal")
    elif any(k in txt for k in ["governo do estado", "secretaria de estado", "companhia", "porto", "aeroporto", "universidade federal", "ministerio"]):
        score -= 1.0
        notas.append("orgao maior ou mais concorrido")

    if "cat" in txt or "certidao de acervo tecnico" in txt:
        score -= 1.5
        notas.append("CAT reduz competitividade")
    if "cao" in txt or "acervo operacional" in txt:
        score -= 0.5
    if any(k in txt for k in ["garantia de proposta", "vistoria obrigatoria", "capital social minimo"]):
        score -= 1.0
        notas.append("habilitacao mais pesada")

    if fonte == "DOU":
        score -= 0.5

    return _to_score_0_10(score), "; ".join(notas[:4]) or "competitividade neutra"


def _fora_escopo_silicon(titulo: str, objeto: str) -> Optional[str]:
    txt = cityboy_core.remover_acentos(f"{titulo} {objeto}".lower())
    # Locacao de iluminacao nao e escopo da Silicon
    if "locacao" in txt and any(k in txt for k in ["luminaria", "luminarias", "projetor", "refletor", "iluminacao"]):
        return "fora_escopo: locacao de iluminacao"
    # Cenica deve ser permanente (nao evento/festa)
    termos_evento = ["festa", "show", "evento", "carnaval", "palco", "decoracao", "natal", "temporario", "feira"]
    if any(k in txt for k in termos_evento) and any(k in txt for k in ["cenica", "rgb", "iluminacao"]):
        return "fora_escopo: cenica para evento/festa"
    return None


def _dou_aviso_tem_escopo(r: Dict[str, Any]) -> bool:
    if str(r.get("fonte", "")).upper() != "DOU":
        return True
    modalidade = str(r.get("modalidade", "")).lower()
    if "aviso" not in modalidade:
        return True
    texto = cityboy_core.remover_acentos(f"{r.get('titulo','')} {r.get('objeto','')}".lower())
    engenharia_keywords = [
        "obra", "obras", "execucao", "implantacao", "instalacao", "construcao",
        "reforma", "intervencao", "infraestrutura", "transformacao",
        "ampliacao", "modernizacao", "revitalizacao", "servico de engenharia",
    ]
    silicon_keywords = [
        "fotovolta", "energia solar", "usina solar", "minigeracao",
        "iluminacao", "luminaria", "projetor", "refletor", "luminotecnico",
        "estadio", "arena", "quadra", "ginasio", "porto", "aeroporto",
        "cenica", "rgb", "fachada", "monumento",
    ]
    tem_engenharia = any(k in texto for k in engenharia_keywords)
    tem_silicon = any(k in texto for k in silicon_keywords)
    return tem_engenharia and tem_silicon


def _is_dou_aviso(r: Dict[str, Any]) -> bool:
    return str(r.get("fonte", "")).upper() == "DOU" and "aviso" in str(r.get("modalidade", "")).lower()


def llm_json(prompt: str, model: str, max_tokens: int = 900) -> Optional[dict]:
    if not OPENAI_API_KEY:
        return None
    models: List[str] = []
    for m in [str(model or "").strip(), MODEL_FALLBACK]:
        if m and m not in models:
            models.append(m)

    try:
        client = openai.OpenAI(api_key=OPENAI_API_KEY)
    except Exception:
        return None

    for m in models:
        try:
            resp = client.chat.completions.create(
                model=m,
                messages=[
                    {"role": "system", "content": "Responda apenas JSON valido."},
                    {"role": "user", "content": prompt},
                ],
                max_tokens=max_tokens,
                timeout=45,
            )
            if not resp.choices:
                continue
            txt = (resp.choices[0].message.content or "").strip()
            if txt.startswith("```"):
                txt = txt.split("\n", 1)[1].rsplit("```", 1)[0].strip()
            parsed = _safe_json_loads(txt)
            if parsed:
                return parsed
        except Exception as e:
            if IA_DEBUG:
                print(f"[IA] Falha no modelo '{m}': {str(e)[:220]}")
            continue
    return None

def _valor_do_pncp_por_id(id_pncp: str) -> float:
    m = re.match(r"(\d+)-\d+-(\d+)/(\d+)", str(id_pncp or "").strip())
    if not m:
        return 0.0
    cnpj, seq, ano = m.group(1), int(m.group(2)), m.group(3)
    try:
        r = requests.get(f"https://pncp.gov.br/api/consulta/v1/orgaos/{cnpj}/compras/{ano}/{seq}", timeout=20)
        if r.status_code != 200:
            return 0.0
        data = r.json() or {}
        for k in ("valorTotalEstimado", "valorTotalHomologado"):
            v = data.get(k)
            if v is None:
                continue
            fv = float(v)
            if fv > 0:
                return fv
    except Exception:
        return 0.0
    return 0.0


def _norm_link(r: Dict[str, Any]) -> Tuple[str, str]:
    link = str(r.get("link", "") or "").strip()
    link_alt = ""
    if str(r.get("fonte", "")).upper() == "PNCP":
        if "/app/compras/" in link:
            link_alt = link
        fix = cityboy_core.pncp_link_from_id(str(r.get("id_externo", "") or ""))
        if fix:
            link = fix
    return link, link_alt


def coletar_fontes(data_ini: datetime, data_fim: datetime) -> List[dict]:
    out: List[dict] = []
    with ThreadPoolExecutor(max_workers=3) as pool:
        fs = {
            pool.submit(cityboy_core.fetch_pncp, data_ini, data_fim): "PNCP",
            pool.submit(cityboy_core.fetch_portal_compras, data_ini, data_fim): "PCP",
            pool.submit(cityboy_core.fetch_dou, data_ini, data_fim): "DOU",
        }
        for fut in as_completed(fs):
            try:
                out.extend(fut.result())
            except Exception as e:
                print(f"[ERRO COLETA {fs[fut]}] {e}")
    return out


def normalizar_editais(brutos: List[dict]) -> Tuple[List[dict], int]:
    rows: List[dict] = []
    sem_link = 0
    for r in brutos:
        link, alt = _norm_link(r)
        if not link:
            sem_link += 1
            continue
        rec = dict(r)
        valor_raw = str(rec.get("valor", "") or "").strip()
        rec["valor_raw"] = valor_raw
        rec["valor_float"] = cityboy_core.extrair_valor_float(valor_raw)
        rec["valor"] = valor_raw
        rec["link"] = link
        rec["link_alternativo"] = alt
        rec.setdefault("edital_fonte", "")
        rows.append(rec)
    return rows, sem_link


def _triagem_single(r: Dict[str, Any]) -> Dict[str, Any]:
    motivo_bloqueio = _fora_escopo_silicon(str(r.get("titulo", "")), str(r.get("objeto", "")))
    if motivo_bloqueio:
        r["categoria_ia_inicial"] = "outro"
        r["escopo_inicial"] = 0.0
        r["motivo_ia_inicial"] = motivo_bloqueio
        r["relevante_ia_inicial"] = "NAO"
        return r

    dou_aviso = _is_dou_aviso(r)
    dou_objeto = _dou_aviso_tem_escopo(r)
    if not dou_objeto:
        r["categoria_ia_inicial"] = "outro"
        r["escopo_inicial"] = 0.0
        r["motivo_ia_inicial"] = "dou_aviso_sem_escopo"
        r["relevante_ia_inicial"] = "NAO"
        return r

    if dou_aviso and dou_objeto:
        r["dou_aviso_objeto"] = True

    prompt = PROMPT_TRIAGEM.format(fonte=r.get("fonte", ""), titulo=(r.get("titulo", "") or "")[:300], objeto=(r.get("objeto", "") or "")[:1400], orgao=(r.get("orgao", "") or "")[:250], valor=r.get("valor_raw", ""), link=r.get("link", ""))
    parsed = llm_json(prompt, MODEL_TRIAGEM, 500) or {}

    cat = _categoria_normalizada(parsed.get("categoria", cityboy_core.inferir_tipo_busca(str(r.get("titulo", "")), str(r.get("objeto", "")), str(r.get("tipo_busca", "iluminacao")))) )
    esc = _to_score_0_10(parsed.get("escopo_0_10", 0))
    txt = cityboy_core.remover_acentos(f"{r.get('titulo','')} {r.get('objeto','')}".lower())
    heur_esc = 0.0
    if cat == "fotovoltaico" and any(k in txt for k in ["fotovolta", "energia solar", "usina solar"]):
        heur_esc = 7.0
    elif cat == "iluminacao_esportiva" and any(k in txt for k in ["estadio", "arena", "quadra", "ginasio", "porto", "aeroporto", "projetor", "refletor", "luminaria"]):
        heur_esc = 6.5
    elif cat == "cenica" and any(k in txt for k in ["cenica", "rgb", "fachada", "monumento"]):
        heur_esc = 6.0
    elif cat in {"fotovoltaico", "iluminacao_esportiva", "cenica"}:
        heur_esc = 6.0
    esc = max(esc, heur_esc)
    rel = cat in {"fotovoltaico", "iluminacao_esportiva", "cenica"} and esc >= ESCOPO_MINIMO_IA1

    r["categoria_ia_inicial"] = cat if rel else "outro"
    r["escopo_inicial"] = round(esc, 1)
    r["motivo_ia_inicial"] = str(parsed.get("motivo", "sem_resposta_ia"))[:200]
    r["relevante_ia_inicial"] = "SIM" if rel else "NAO"
    return r


def filtro_ia_objeto(rows: List[dict]) -> List[dict]:
    print(f"\n[Filtro 1] IA objeto em {len(rows)} registros...")
    with ThreadPoolExecutor(max_workers=TRIAGEM_WORKERS) as pool:
        futs = [pool.submit(_triagem_single, r) for r in rows]
        for f in as_completed(futs):
            try:
                f.result()
            except Exception:
                pass
    ok = [r for r in rows if r.get("relevante_ia_inicial") == "SIM"]
    print(f"  [IA-1] aprovados={len(ok)} reprovados={len(rows)-len(ok)}")
    return ok


def _upd_price_status(r: Dict[str, Any]) -> None:
    th = _threshold_categoria(r.get("categoria_ia_inicial", "outro"))
    val = float(r.get("valor_float", 0) or 0)
    fonte = str(r.get("fonte", "")).upper()
    if fonte == "DOU":
        # DOU costuma trazer apenas aviso/escopo. Valor nao participa da decisao financeira.
        r["price_threshold"] = ""
        r["price_status"] = "nao_aplicavel_dou"
        return
    r["price_threshold"] = th
    if val <= 0:
        r["price_status"] = "missing_value"
    elif val >= th:
        r["price_status"] = "ok"
    else:
        r["price_status"] = "below_threshold"


def filtro_preco_mecanico(rows: List[dict], sem_filtro_valor: bool = False) -> List[dict]:
    for r in rows:
        _upd_price_status(r)
    print(
        f"\n[Filtro 2] sem corte mecanico de valor | total={len(rows)} "
        f"sem_valor={sum(1 for r in rows if r.get('price_status')=='missing_value')} "
        f"dou_na={sum(1 for r in rows if r.get('price_status')=='nao_aplicavel_dou')} "
        f"abaixo_piso={sum(1 for r in rows if r.get('price_status')=='below_threshold')}"
    )
    return rows


def enriquecer_documentos_e_valor(rows: List[dict], rapido: bool = False) -> List[dict]:
    if not rapido:
        cityboy_core.enriquecer_editais(rows)
    for r in rows:
        if float(r.get("valor_float", 0) or 0) > 0:
            _upd_price_status(r)
            continue
        if str(r.get("fonte", "")).upper() == "DOU":
            # DOU tratado como escopo de aviso; nao inferir valor por regex de texto.
            _upd_price_status(r)
            continue
        val = 0.0
        if str(r.get("fonte", "")).upper() == "PNCP":
            val = _valor_do_pncp_por_id(str(r.get("id_externo", "")))
        if val <= 0 and r.get("edital_texto"):
            val = cityboy_core.extrair_valor_float(cityboy_core.extrair_valor_texto(str(r.get("edital_texto", ""))))
        if val <= 0:
            val = cityboy_core.extrair_valor_float(cityboy_core.extrair_valor_texto(str(r.get("objeto", ""))))
        if val > 0:
            r["valor_float"] = round(val, 2)
            if not r.get("valor_raw"):
                r["valor_raw"] = f"{val:.2f}"
            r["valor"] = r["valor_raw"]
        _upd_price_status(r)
    return rows

def _pontuar_single(r: Dict[str, Any]) -> Dict[str, Any]:
    texto_edital = str(r.get("edital_texto", "") or "").strip()
    faltou_documento = not bool(texto_edital)
    if faltou_documento:
        texto_edital = str(r.get("objeto", "") or "")[:2500]

    is_dou_aviso_objeto = bool(r.get("dou_aviso_objeto"))
    prompt = PROMPT_SCORE.format(
        fonte=r.get("fonte", ""), categoria=r.get("categoria_ia_inicial", "outro"), titulo=(r.get("titulo", "") or "")[:300], orgao=(r.get("orgao", "") or "")[:300], local_uf=r.get("local_uf", ""), objeto=(r.get("objeto", "") or "")[:1200], valor=r.get("valor_raw", ""), modalidade=r.get("modalidade", ""), data_fim_propostas=r.get("data_fim_propostas", ""), link=r.get("link", ""), edital_fonte=r.get("edital_fonte", "nao_enriquecido"), texto_edital=texto_edital[:8000]
    )
    parsed = llm_json(prompt, MODEL_SCORE, 2500) or {}
    escopo = _score_escopo_padrao(r, texto_edital)
    valor = _score_valor_padrao(r)
    tecnico, tecnico_obs = _score_tecnico_padrao(r, texto_edital)
    competitividade, competitividade_obs = _score_competitividade_padrao(r, texto_edital)
    prazo = 0.0
    risco = 0.0
    if not parsed:
        parsed = {"resumo": "fallback heuristico: IA indisponivel no momento"}

    fonte_upper = str(r.get("fonte", "")).upper()
    faltou_valor = float(r.get("valor_float", 0) or 0) <= 0 and fonte_upper != "DOU"
    ps = str(r.get("price_status", ""))
    dim_scores = {
        "escopo": escopo,
        "valor": valor,
        "tecnico": tecnico,
        "competitividade": competitividade,
    }
    dim_available = {
        "escopo": True,
        "valor": not faltou_valor,
        "tecnico": True,
        "competitividade": True,
    }
    used_dims = [dim for dim, ok in dim_available.items() if ok]
    total_weight = sum(PESOS_SCORE.get(f"{dim}_0_10", 0.0) for dim in used_dims)
    if total_weight > 0:
        weighted = sum(dim_scores[dim] * PESOS_SCORE.get(f"{dim}_0_10", 0.0) * 10 for dim in used_dims)
        score_total = round(weighted / total_weight, 1)
    else:
        score_total = 0.0
    if is_dou_aviso_objeto:
        aprovacao_tecnica = escopo >= ESCOPO_MINIMO_IA2
    else:
        aprovacao_tecnica = escopo >= ESCOPO_MINIMO_IA2 and tecnico >= 6.0

    if fonte_upper == "DOU" or ps in {"nao_aplicavel_dou", "missing_value"}:
        aprovacao_financeira = "pendente_sem_valor"
    elif ps == "below_threshold":
        aprovacao_financeira = "reprovado_valor"
    elif ps == "ok":
        aprovacao_financeira = "aprovado_valor"
    else:
        aprovacao_financeira = "pendente_sem_valor"

    rel = bool(score_total >= SCORE_MINIMO)

    if not faltou_documento and not faltou_valor:
        conf = "alta"
    elif faltou_documento and faltou_valor:
        conf = "baixa"
    else:
        conf = "media"

    if rel and aprovacao_financeira == "pendente_sem_valor":
        motivo_final = "aprovado_sem_valor"
    elif rel and aprovacao_financeira == "reprovado_valor":
        motivo_final = "aprovado_por_score_valor_baixo"
    elif rel:
        motivo_final = "aprovado_completo"
    elif score_total < SCORE_MINIMO:
        motivo_final = "score_abaixo_minimo"
    elif ps == "below_threshold":
        motivo_final = "valor_abaixo_limite"
    elif faltou_documento and faltou_valor:
        motivo_final = "sem_documento_e_valor"
    elif faltou_documento:
        motivo_final = "sem_documento"
    elif faltou_valor:
        motivo_final = "sem_valor"
    else:
        motivo_final = "score_abaixo_minimo"

    resumo_partes = [
        f"escopo={escopo:.1f}/10",
        f"valor={valor:.1f}/10",
        f"tecnico={tecnico:.1f}/10",
        f"competitividade={competitividade:.1f}/10",
        f"tecnico_obs={tecnico_obs}",
        f"competitividade_obs={competitividade_obs}",
    ]
    resumo_ia = str(parsed.get("resumo", "")).strip()
    if resumo_ia:
        resumo_partes.append(f"ia={resumo_ia[:180]}")

    r.update({
        "score_total_edital": score_total, "score_escopo": escopo, "score_valor": valor, "score_tecnico": tecnico, "score_competitividade": competitividade, "score_prazo": prazo, "score_risco": risco,
        "resumo_pontuacao": " | ".join(resumo_partes)[:500], "consorcio": str(parsed.get("consorcio", "nao_informado"))[:40],
        "qualificacao_tecnica": str(parsed.get("qualificacao_tecnica", tecnico_obs or "nao_informado"))[:300], "prazo_execucao": str(parsed.get("prazo_execucao", "nao_informado"))[:200],
        "valor_unitario_obs": str(parsed.get("valor_unitario_obs", "nao_informado"))[:300], "especificacoes_obs": str(parsed.get("especificacoes_obs", tecnico_obs or "nao_informado"))[:300], "motivos_impugnacao": str(parsed.get("motivos_impugnacao", competitividade_obs or "nao_informado"))[:300],
        "faltou_documento": "SIM" if faltou_documento else "NAO",
        "faltou_valor": "SIM" if faltou_valor else "NAO",
        "aprovacao_tecnica": "SIM" if aprovacao_tecnica else "NAO",
        "aprovacao_financeira": aprovacao_financeira,
        "pendencia_comercial": "SIM" if (rel and aprovacao_financeira == "pendente_sem_valor") else "NAO",
        "confianca_score": conf, "relevante_ia_final": "SIM" if rel else "NAO", "motivo_desqualificacao_final": motivo_final,
    })
    return r


def pontuar_e_decidir_final(rows: List[dict]) -> List[dict]:
    print(f"\n[Filtro 3] IA2 em {len(rows)} registros...")
    with ThreadPoolExecutor(max_workers=SCORE_WORKERS) as pool:
        futs = [pool.submit(_pontuar_single, r) for r in rows]
        for f in as_completed(futs):
            try:
                f.result()
            except Exception:
                pass
    ok = [r for r in rows if float(r.get("score_total_edital", 0) or 0) >= SCORE_MINIMO]
    print(f"  [IA-2] score>={SCORE_MINIMO:.0f} => {len(ok)} | score<{SCORE_MINIMO:.0f} => {len(rows)-len(ok)}")
    return rows


def auditar_cobertura_docs(rows: List[dict]) -> Dict[str, Any]:
    por: Dict[str, Dict[str, int]] = {}
    for r in rows:
        f = str(r.get("fonte", "N/A"))
        por.setdefault(f, {"total": 0, "com_edital": 0})
        por[f]["total"] += 1
        if r.get("edital_texto"):
            por[f]["com_edital"] += 1
    total = len(rows)
    com = sum(v["com_edital"] for v in por.values())
    print("\n[Docs] Cobertura por fonte:")
    for f, d in sorted(por.items()):
        pct = (d["com_edital"] / d["total"] * 100) if d["total"] else 0
        print(f"  {f}: {d['com_edital']}/{d['total']} ({pct:.1f}%)")
    return {"por_fonte": por, "total": total, "com_texto": com}


def salvar_csv(rows: List[dict], di: datetime, df: datetime) -> str:
    pasta = os.path.dirname(os.path.abspath(__file__))
    nome = f"licitacoes_cityboy_{di.strftime('%Y%m%d')}.csv" if di.date() == df.date() else f"licitacoes_cityboy_{di.strftime('%Y%m%d')}_{df.strftime('%Y%m%d')}.csv"
    path = os.path.join(pasta, nome)
    with open(path, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.DictWriter(f, fieldnames=CSV_COLUMNS, delimiter=";")
        w.writeheader()
        for r in rows:
            w.writerow({c: r.get(c, "") for c in CSV_COLUMNS})
    return path


def _key_edital(r: Dict[str, Any]) -> str:
    fonte = str(r.get("fonte", "") or "").lower().strip()
    id_ext = str(r.get("id_externo", "") or "").lower().strip()
    if id_ext:
        return f"id::{fonte}::{id_ext}"
    link = str(r.get("link", "") or "").lower().strip()
    if link:
        return f"link::{link}"
    return f"fallback::{fonte}::{str(r.get('titulo','')).lower()}::{str(r.get('orgao','')).lower()}::{str(r.get('data_publicacao','')).lower()}"


def atualizar_csv_geral(rows: List[dict]) -> str:
    pasta = os.path.dirname(os.path.abspath(__file__))
    path = os.path.join(pasta, "licitacoes_cityboy_geral.csv")
    atuais: List[Dict[str, Any]] = []
    if os.path.exists(path):
        try:
            with open(path, "r", newline="", encoding="utf-8-sig") as f:
                atuais = list(csv.DictReader(f, delimiter=";"))
        except Exception:
            pass
    seen = set()
    merged: List[Dict[str, Any]] = []
    for r in atuais + rows:
        k = _key_edital(r)
        if k in seen:
            continue
        seen.add(k)
        merged.append(r)
    with open(path, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.DictWriter(f, fieldnames=CSV_COLUMNS, delimiter=";")
        w.writeheader()
        for r in merged:
            w.writerow({c: r.get(c, "") for c in CSV_COLUMNS})
    return path


def _fmt_money(v: Any) -> str:
    try:
        f = float(v)
    except Exception:
        f = 0.0
    return "nao informado" if f <= 0 else f"R$ {f:,.2f}"


def montar_mensagem_slack(aprovados: List[dict], di: datetime, df: datetime, docs: Dict[str, Any], counts: Dict[str, int], finais: List[dict]) -> str:
    cat = Counter(_categoria_normalizada(r.get("categoria_ia_inicial", "outro")) for r in finais)
    miss_price = sum(1 for r in aprovados if r.get("price_status") in {"missing_value", "nao_aplicavel_dou"})
    miss_doc = sum(1 for r in aprovados if r.get("faltou_documento") == "SIM")
    aprov_sem_valor = sum(1 for r in aprovados if str(r.get("pendencia_comercial", "NAO")) == "SIM")
    lines = [
        "*CityBoy Pipeline - Resumo*",
        f"Periodo: {di.strftime('%d/%m/%Y')} a {df.strftime('%d/%m/%Y')}",
        f"Coletados: {counts.get('coletados',0)} | Normalizados: {counts.get('normalizados',0)} | IA-1 Escopo: {counts.get('ia1',0)} | IA-2 Pontuados: {counts.get('ia2',0)} | Finais>=60: {len(aprovados)}",
        f"Cobertura docs: {docs.get('com_texto',0)}/{docs.get('total',0)}",
        f"Distribuicao: solar={cat.get('fotovoltaico',0)} | iluminacao_esportiva={cat.get('iluminacao_esportiva',0)} | cenica={cat.get('cenica',0)}",
        f"Pendentes comerciais (sem valor): {aprov_sem_valor}",
        "",
        "*Ranking de aprovados*",
    ]
    for i, r in enumerate(sorted(aprovados, key=lambda x: float(x.get("score_total_edital", 0) or 0), reverse=True), 1):
        flags = []
        if r.get("faltou_documento") == "SIM":
            flags.append("sem_documento")
        if r.get("faltou_valor") == "SIM":
            flags.append("sem_valor")
        if r.get("faltou_documento") == "SIM" and r.get("relevante_ia_final") == "SIM":
            flags.append("aprovacao_por_escopo")
        fonte = str(r.get("fonte", "N/A")).upper()
        tipo_filtro = _categoria_normalizada(r.get("categoria_ia_inicial", "outro"))
        lines.extend([
            f"{i}. [{fonte}] [{tipo_filtro}] | score {r.get('score_total_edital','0')}",
            f"   {str(r.get('titulo',''))[:120]}",
            f"   {r.get('orgao','N/A')} | {r.get('local_uf','N/A')} | {r.get('modalidade','N/A')}",
            f"   Valor: {_fmt_money(r.get('valor_float',0))}",
            f"   Aprovacao tecnica: {r.get('aprovacao_tecnica','NAO')} | financeira: {r.get('aprovacao_financeira','pendente_sem_valor')}",
            f"   Escopo inicial: {r.get('escopo_inicial','0')} | Motivo triagem: {str(r.get('motivo_ia_inicial','N/A'))[:140]}",
            f"   Motivo: {str(r.get('resumo_pontuacao','N/A'))[:180]}",
            f"   Link: {r.get('link','')}",
            f"   Flags: {', '.join(flags) if flags else 'sem_alertas'}",
        ])
    lines.extend(["", "*Observacoes de risco*", f"Aprovados com valor ausente: {miss_price}", f"Aprovados sem documento: {miss_doc}"])
    return "\n".join(lines)


def _slack_client() -> Optional[Any]:
    if not SLACK_BOT_TOKEN or not WebClient:
        return None
    try:
        return WebClient(token=SLACK_BOT_TOKEN)
    except Exception:
        return None

def publicar_slack(msg: str) -> None:
    if not msg.strip():
        return
    cli = _slack_client()
    if not cli or not SLACK_CHANNEL_ID:
        print("[Slack] Nao configurado; mensagem nao enviada.")
        return
    try:
        cli.chat_postMessage(channel=SLACK_CHANNEL_ID, text=msg)
        print("[Slack] Mensagem enviada.")
    except Exception as e:
        print(f"[Slack] Erro envio: {e}")


def _dedup_key(r: Dict[str, Any]) -> str:
    fonte = str(r.get("fonte", "") or "").strip().lower()
    id_ext = str(r.get("id_externo", "") or "").strip().lower()
    if id_ext:
        return f"id::{fonte}::{id_ext}"
    link = str(r.get("link", "") or "").strip().lower()
    if link:
        return "link::" + hashlib.sha1(link.encode("utf-8")).hexdigest()[:16]
    return "fallback::" + hashlib.sha1((str(r.get("titulo", "")) + str(r.get("orgao", ""))).encode("utf-8")).hexdigest()[:16]


def _dedup_index_path() -> str:
    return os.path.join(os.path.dirname(os.path.abspath(__file__)), "pipedrive_dedup_index.json")


def _load_dedup_index() -> Dict[str, str]:
    p = _dedup_index_path()
    if not os.path.exists(p):
        return {}
    try:
        with open(p, "r", encoding="utf-8") as f:
            data = json.load(f)
        if isinstance(data, dict):
            return {str(k): str(v) for k, v in data.items()}
    except Exception:
        pass
    return {}


def _save_dedup_index(idx: Dict[str, str]) -> None:
    try:
        with open(_dedup_index_path(), "w", encoding="utf-8") as f:
            json.dump(idx, f, ensure_ascii=True, indent=2)
    except Exception:
        pass


def _buscar_org(local: str, uf: str) -> Optional[int]:
    try:
        rs = requests.get(f"{PIPEDRIVE_BASE_URL}/organizations/search?term={local}&fields=name&exact_match=true&api_token={PIPEDRIVE_API_TOKEN}", timeout=20)
        if rs.status_code == 200:
            items = (rs.json().get("data") or {}).get("items") or []
            if items:
                return int(items[0]["item"]["id"])
        rc = requests.post(f"{PIPEDRIVE_BASE_URL}/organizations?api_token={PIPEDRIVE_API_TOKEN}", json={"name": local, "address": f"{local}, {uf}, Brasil"}, timeout=20)
        if rc.status_code == 201:
            return int(rc.json()["data"]["id"])
    except Exception:
        return None
    return None


def _buscar_lead_por_key(key: str) -> Optional[str]:
    try:
        r = requests.get(f"{PIPEDRIVE_BASE_URL}/leads/search", params={"term": key, "fields": "title", "exact_match": "true", "api_token": PIPEDRIVE_API_TOKEN}, timeout=20)
        if r.status_code != 200:
            return None
        items = (r.json().get("data") or {}).get("items") or []
        for it in items:
            lid = (it.get("item") or {}).get("id")
            if lid:
                return str(lid)
    except Exception:
        return None
    return None


def _nota_texto(r: Dict[str, Any], key: str) -> str:
    return (
        f"DEDUP_KEY: {key}\n"
        f"FONTE: {str(r.get('fonte','N/A')).upper()}\n"
        f"TIPO_BUSCA: {r.get('tipo_busca','N/A')}\n"
        f"TERMO_ENCONTRADO: {r.get('termo_encontrado','N/A')}\n"
        f"TITULO: {r.get('titulo','N/A')}\n"
        f"ORGAO: {r.get('orgao','N/A')}\n"
        f"LOCAL_UF: {r.get('local_uf','N/A')}\n"
        f"MODALIDADE: {r.get('modalidade','N/A')}\n"
        f"DATA_PUBLICACAO: {r.get('data_publicacao','N/A')}\n"
        f"DATA_FIM_PROPOSTAS: {r.get('data_fim_propostas','N/A')}\n"
        f"ID_EXTERNO: {r.get('id_externo','N/A')}\n"
        f"CATEGORIA: {_categoria_normalizada(r.get('categoria_ia_inicial','outro'))}\n"
        f"ESCOPO_INICIAL: {r.get('escopo_inicial','0')}\n"
        f"MOTIVO_IA_INICIAL: {r.get('motivo_ia_inicial','N/A')}\n"
        f"Score total: {r.get('score_total_edital','0')}\n"
        f"Confianca: {r.get('confianca_score','N/A')}\n"
        f"Aprovacao tecnica: {r.get('aprovacao_tecnica','NAO')}\n"
        f"Aprovacao financeira: {r.get('aprovacao_financeira','pendente_sem_valor')}\n"
        f"Pendencia comercial: {r.get('pendencia_comercial','NAO')}\n"
        f"Motivo final: {r.get('motivo_desqualificacao_final','N/A')}\n"
        f"Price status: {r.get('price_status','N/A')}\n"
        f"Price threshold: {r.get('price_threshold','N/A')}\n"
        f"Edital fonte texto: {r.get('edital_fonte','N/A')}\n"
        f"Resumo: {r.get('resumo_pontuacao','N/A')}\n"
        f"Qualificacao tecnica: {r.get('qualificacao_tecnica','N/A')}\n"
        f"Consorcio: {r.get('consorcio','N/A')}\n"
        f"Prazo execucao: {r.get('prazo_execucao','N/A')}\n"
        f"Motivos impugnacao: {r.get('motivos_impugnacao','N/A')}\n"
        f"Objeto: {str(r.get('objeto','N/A'))[:1500]}\n"
        f"Valor_float: {r.get('valor_float','0')}\n"
        f"Valor_raw: {r.get('valor_raw','N/A')}\n"
        f"Faltou documento: {r.get('faltou_documento','NAO')}\n"
        f"Faltou valor: {r.get('faltou_valor','NAO')}\n"
        f"Link do edital: {r.get('link','')}"
    )


def sincronizar_pipedrive(aprovados: List[dict]) -> None:
    if not PIPEDRIVE_API_TOKEN:
        print("[Pipe] Token nao configurado; nada enviado.")
        return
    criados = 0
    atualizados = 0
    dedup_idx = _load_dedup_index()
    for r in aprovados:
        try:
            local, uf = (str(r.get("local_uf", "N/A/NA")).split("/") + [""])[:2]
            local = local.strip().title() if local.strip() else "N/A"
            uf = uf.strip().upper() if uf.strip() else "NA"
            org_id = _buscar_org(local, uf)
            if not org_id:
                continue
            key = _dedup_key(r)
            lead_id = dedup_idx.get(key) or _buscar_lead_por_key(key)
            score = float(r.get("score_total_edital", 0) or 0)
            valor = float(r.get("valor_float", 0) or 0)
            orgao = str(r.get("orgao", "N/A")).strip() or "N/A"
            cat = _categoria_normalizada(r.get("categoria_ia_inicial", "outro"))
            title = f"[KEY {key}] [{str(r.get('fonte','N/A')).upper()}][{cat.upper()}][SCORE {score:.1f}] {orgao}"
            exp = None
            m = re.search(r"\d{4}-\d{2}-\d{2}", str(r.get("data_fim_propostas", "") or ""))
            if m:
                exp = m.group(0)
            payload: Dict[str, Any] = {"title": title, "value": {"amount": round(valor, 2), "currency": "BRL"}, "organization_id": org_id, "visible_to": "3"}
            if exp:
                payload["expected_close_date"] = exp
            if str(r.get("fonte", "")).upper() == "DOU" and PIPEDRIVE_LEAD_LABEL_AVISO_ID:
                try:
                    payload["label_ids"] = [int(PIPEDRIVE_LEAD_LABEL_AVISO_ID)]
                except Exception:
                    pass
            if not lead_id:
                cr = requests.post(f"{PIPEDRIVE_BASE_URL}/leads?api_token={PIPEDRIVE_API_TOKEN}", json=payload, timeout=20)
                if cr.status_code != 201:
                    print(f"[Pipe] Falha lead ({cr.status_code}) {cr.text[:140]}")
                    continue
                lead_id = str(cr.json()["data"]["id"])
                criados += 1
            else:
                requests.patch(f"{PIPEDRIVE_BASE_URL}/leads/{lead_id}?api_token={PIPEDRIVE_API_TOKEN}", json=payload, timeout=20)
                atualizados += 1
            dedup_idx[key] = str(lead_id)
            requests.post(f"{PIPEDRIVE_BASE_URL}/notes?api_token={PIPEDRIVE_API_TOKEN}", json={"content": _nota_texto(r, key), "lead_id": lead_id}, timeout=20)
            due = datetime.now() + timedelta(days=2)
            if due.weekday() == 5:
                due = datetime.now() + timedelta(days=1)
            elif due.weekday() == 6:
                due = datetime.now() + timedelta(days=3)
            requests.post(f"{PIPEDRIVE_BASE_URL}/activities?api_token={PIPEDRIVE_API_TOKEN}", json={"subject": "Analisar Edital", "done": 0, "type": "task", "due_date": due.strftime("%Y-%m-%d"), "due_time": due.strftime("%H:%M:%S"), "lead_id": lead_id, "note": "Revisar edital e decidir participacao."}, timeout=20)
        except Exception:
            print("[Pipe] Erro ao sincronizar lead:\n" + traceback.format_exc())
    _save_dedup_index(dedup_idx)
    print(f"[Pipe] Leads criados: {criados} | atualizados: {atualizados} | total aprovados: {len(aprovados)}")


def rodar_pipeline(data_ini: datetime, data_fim: datetime, rapido: bool = False, sem_filtro_valor: bool = False, sem_integracoes: bool = False) -> Dict[str, Any]:
    print("=" * 80)
    print("CITYBOY ORCHESTRATOR (DOU + PNCP + PCP | 3 filtros)")
    print(f"Periodo: {data_ini.strftime('%d/%m/%Y')} a {data_fim.strftime('%d/%m/%Y')}")
    print("Filtro mecanico de valor: OFF (pipeline usa apenas nome + IA-1 + IA-2 + score final)")
    print(f"Enriquecimento docs: {'OFF (--rapido)' if rapido else 'ON'}")
    print(f"Integracoes: {'OFF (--sem-integracoes)' if sem_integracoes else 'ON'}")
    print("=" * 80)

    t0 = time.time()
    coletados = coletar_fontes(data_ini, data_fim)
    norm, sem_link = normalizar_editais(coletados)
    if sem_link:
        print(f"[Coleta] Registros sem link descartados: {sem_link}")
    base = cityboy_core.dedup_e_filtrar(norm, filtrar_valor=False)
    ia1 = filtro_ia_objeto(base)
    pos_nome = filtro_preco_mecanico(ia1, sem_filtro_valor=sem_filtro_valor)
    enri = enriquecer_documentos_e_valor(pos_nome, rapido=rapido)
    docs = auditar_cobertura_docs(enri)
    finais = pontuar_e_decidir_final(enri)
    aprov = [r for r in finais if float(r.get("score_total_edital", 0) or 0) >= SCORE_MINIMO]

    counts = {"coletados": len(coletados), "normalizados": len(norm), "ia1": len(ia1), "ia2": len(finais)}
    csv_path = salvar_csv(finais, data_ini, data_fim)
    csv_geral = atualizar_csv_geral(finais)

    print(f"\n[CSV] Salvo em: {csv_path}")
    print(f"[CSV] Geral acumulado: {csv_geral}")

    if not sem_integracoes:
        publicar_slack(montar_mensagem_slack(aprov, data_ini, data_fim, docs, counts, finais))
        sincronizar_pipedrive(aprov)
    else:
        print("[Integracoes] Slack/Pipedrive pulados por parametro.")

    elapsed = time.time() - t0
    print(f"\n[Resumo] Coletados={len(coletados)} | Base={len(base)} | IA1={len(ia1)} | IA2={len(finais)} | Final score>={SCORE_MINIMO:.0f}={len(aprov)}")
    print(f"[Resumo] Tempo total: {elapsed:.0f}s")
    print("=" * 80)

    return {"coletados": len(coletados), "base": len(base), "ia1": len(ia1), "ia2": len(finais), "aprovados": len(aprov), "csv": csv_path, "csv_geral": csv_geral, "docs": docs}


def _intervalo_schedule_agora(agora: Optional[datetime] = None) -> Tuple[datetime, datetime]:
    agora = agora or datetime.now()
    hoje = normalizar_dia(agora)
    if hoje.weekday() == 0:
        data_ini = hoje - timedelta(days=3)
        data_fim = hoje - timedelta(days=1)
        return normalizar_dia(data_ini), fim_do_dia(data_fim)
    ontem = hoje - timedelta(days=1)
    return normalizar_dia(ontem), fim_do_dia(ontem)


def executar_dia_anterior(rapido: bool, sem_filtro_valor: bool, sem_integracoes: bool) -> Dict[str, Any]:
    data_ini, data_fim = _intervalo_schedule_agora()
    return rodar_pipeline(data_ini, data_fim, rapido=rapido, sem_filtro_valor=sem_filtro_valor, sem_integracoes=sem_integracoes)


def _schedule_times(horario: str) -> List[str]:
    raw = (horario or "").strip() or _env("SCHEDULE_TIMES", "") or _env("SCHEDULE_TIME", "08:00")
    vals = [x.strip() for x in raw.split(",") if x.strip()]
    ok = [x for x in vals if re.match(r"^\d{2}:\d{2}$", x)]
    return ok or ["08:00"]


def iniciar_schedule(horario: str, rapido: bool, sem_filtro_valor: bool, sem_integracoes: bool) -> None:
    if schedule is None:
        raise RuntimeError("Pacote 'schedule' nao esta instalado no ambiente.")
    for h in _schedule_times(horario):
        schedule.every().monday.at(h).do(executar_dia_anterior, rapido=rapido, sem_filtro_valor=sem_filtro_valor, sem_integracoes=sem_integracoes)
        schedule.every().tuesday.at(h).do(executar_dia_anterior, rapido=rapido, sem_filtro_valor=sem_filtro_valor, sem_integracoes=sem_integracoes)
        schedule.every().wednesday.at(h).do(executar_dia_anterior, rapido=rapido, sem_filtro_valor=sem_filtro_valor, sem_integracoes=sem_integracoes)
        schedule.every().thursday.at(h).do(executar_dia_anterior, rapido=rapido, sem_filtro_valor=sem_filtro_valor, sem_integracoes=sem_integracoes)
        schedule.every().friday.at(h).do(executar_dia_anterior, rapido=rapido, sem_filtro_valor=sem_filtro_valor, sem_integracoes=sem_integracoes)
    print("[Schedule] Ativado (segunda a sexta) para dia anterior.")
    while True:
        schedule.run_pending()
        time.sleep(1)


def _default_data_ini() -> datetime:
    return normalizar_dia(datetime.now() - timedelta(days=1))


def _data_2502_ate_ontem() -> Tuple[datetime, datetime]:
    hoje = datetime.now()
    di = datetime.strptime(f"25/02/{hoje.year}", "%d/%m/%Y")
    ontem = normalizar_dia(hoje - timedelta(days=1))
    return normalizar_dia(di), fim_do_dia(ontem)


def main() -> None:
    p = argparse.ArgumentParser(description="Main orquestrador para cityboy")
    p.add_argument("--de", dest="data_de", help="Data inicio (DD/MM/YYYY)")
    p.add_argument("--ate", dest="data_ate", help="Data fim (DD/MM/YYYY)")
    p.add_argument("--rapido", action="store_true", help="Pula enriquecimento de documentos")
    p.add_argument("--sem-filtro-valor", action="store_true", help="Desativa filtro mecanico de valor")
    p.add_argument("--sem-integracoes", action="store_true", help="Nao envia para Slack/Pipedrive")
    group = p.add_mutually_exclusive_group()
    group.add_argument("--schedule", dest="schedule", action="store_true", help="Mantem processo ativo em schedule (padrao)")
    group.add_argument("--no-schedule", dest="schedule", action="store_false", help="Executa apenas uma vez sem schedule")
    p.set_defaults(schedule=True)
    p.add_argument("--horario", default="", help="Horario(s) do schedule")
    p.add_argument("--teste-2502-ate-ontem", action="store_true", help="Executa teste de 25/02 ate ontem")
    args = p.parse_args()

    if not OPENAI_API_KEY:
        print("[Aviso] OPENAI_API_KEY nao definido. Rodando em fallback heuristico.")
    if not args.sem_integracoes and (not SLACK_BOT_TOKEN or not SLACK_CHANNEL_ID or not PIPEDRIVE_API_TOKEN):
        raise RuntimeError("Variaveis de integracao ausentes (SLACK/PIPEDRIVE).")

    if args.teste_2502_ate_ontem:
        di, df = _data_2502_ate_ontem()
    else:
        di = parse_data(args.data_de) if args.data_de else _default_data_ini()
        df = parse_data(args.data_ate) if args.data_ate else di
        di = normalizar_dia(di)
        df = fim_do_dia(df)

    rodar_pipeline(di, df, rapido=args.rapido, sem_filtro_valor=args.sem_filtro_valor, sem_integracoes=args.sem_integracoes)

    if args.schedule:
        iniciar_schedule(args.horario, rapido=args.rapido, sem_filtro_valor=args.sem_filtro_valor, sem_integracoes=args.sem_integracoes)


if __name__ == "__main__":
    main()
