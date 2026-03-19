#!/usr/bin/env python3
import argparse
import html
import json
import re
import subprocess
from dataclasses import asdict, dataclass, field
from typing import Dict, List, Optional, Sequence, Tuple
from urllib.parse import urljoin, urlparse

from bs4 import BeautifulSoup


USER_AGENT = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
    "AppleWebKit/537.36 (KHTML, like Gecko) "
    "Chrome/125.0.0.0 Safari/537.36"
)

URL_RE = re.compile(r"https?://[^\s<>)\"]+")
BARE_DOMAIN_RE = re.compile(r"\b(?:www\.)?[a-z0-9][a-z0-9.-]+\.[a-z]{2,}(?:/[^\s<>)\"]*)?\b", re.I)
EMAIL_RE = re.compile(r"\b[a-z0-9._%+-]+@[a-z0-9.-]+\.[a-z]{2,}\b", re.I)


@dataclass
class Candidate:
    url: str
    source_type: str
    confidence: float
    evidence: str


@dataclass
class NoticeData:
    source_url: str
    title: str
    publication_date: str
    organ: str
    body_text: str
    modality: str
    process_number: Optional[str]
    auction_number: Optional[str]
    urls: List[str] = field(default_factory=list)
    emails: List[str] = field(default_factory=list)
    candidates: List[Candidate] = field(default_factory=list)


def fetch_html(url: str) -> str:
    cmd = [
        "curl",
        "-L",
        "--silent",
        "--show-error",
        "--max-time",
        "45",
        "-A",
        USER_AGENT,
        "-H",
        "Accept-Language: pt-BR,pt;q=0.9,en;q=0.8",
        "-H",
        "Accept: text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
        url,
    ]
    return subprocess.check_output(cmd, text=True)


def clean_text(text: str) -> str:
    text = re.sub(r"\r", "", text)
    text = re.sub(r"[ \t]+", " ", text)
    text = re.sub(r"\n{2,}", "\n", text)
    return text.strip()


def normalize_url(value: str) -> str:
    value = value.strip().strip(".,);")
    if value.startswith(("http://", "https://")):
        return value
    return f"https://{value}"


def extract_urls_and_emails(text: str) -> Tuple[List[str], List[str]]:
    emails = sorted(set(EMAIL_RE.findall(text)))
    masked = text
    for email in emails:
        masked = masked.replace(email, " ")

    urls = sorted({normalize_url(match.group(0)) for match in URL_RE.finditer(masked)})
    for match in BARE_DOMAIN_RE.finditer(masked):
        domain = match.group(0)
        if domain.lower().startswith(("doi.", "art.", "lei.")) or domain.lower().endswith(".2026"):
            continue
        norm = normalize_url(domain)
        host = urlparse(norm).hostname or ""
        if host and "." in host:
            urls.append(norm)
    return sorted(set(urls)), emails


def extract_notice(url: str) -> NoticeData:
    html = fetch_html(url)
    soup = BeautifulSoup(html, "html.parser")
    article = soup.select_one("article#materia")
    if not article:
        raise RuntimeError(f"Nao foi possivel localizar o artigo principal em {url}")

    body_text = clean_text(article.get_text("\n", strip=True))
    publication_date = ""
    organ = ""
    title = ""
    lines = [line.strip() for line in body_text.splitlines() if line.strip()]

    for idx, line in enumerate(lines):
        if line == "Publicado em:" and idx + 1 < len(lines):
            publication_date = lines[idx + 1]
        if line == "Órgão:" and idx + 1 < len(lines):
            organ = lines[idx + 1]
            if idx + 2 < len(lines):
                title = lines[idx + 2]
            break

    if not title:
        title = soup.title.get_text(" ", strip=True) if soup.title else ""

    urls, emails = extract_urls_and_emails(body_text)

    modality = lines[0] if lines else ""
    if title:
        modality = title
    process_number = search_first(
        body_text,
        [
            r"PROCESSO(?: ADMINISTRATIVO)?\s*N[º°o]?\s*([0-9./-]+)",
            r"Processo(?: Administrativo)?\s*n[º°o]?\s*([0-9./-]+)",
        ],
    )
    auction_number = search_first(
        body_text,
        [
            r"(?:PREG[AÃ]O(?: ELETR[OÔ]NICO)?|CONCORR[ÊE]NCIA(?: ELETR[OÔ]NICA)?)\s*N[º°o]?\s*([0-9./-]+)",
            r"(?:Preg[aã]o(?: Eletr[oô]nico)?|Concorr[êe]ncia(?: Eletr[oô]nica)?)\s*n[º°o]?\s*([0-9./-]+)",
        ],
    )

    notice = NoticeData(
        source_url=url,
        title=title,
        publication_date=publication_date,
        organ=organ,
        body_text=body_text,
        modality=modality,
        process_number=process_number,
        auction_number=auction_number,
        urls=urls,
        emails=emails,
    )
    notice.candidates = rank_candidates(notice)
    return notice


def search_first(text: str, patterns: Sequence[str]) -> Optional[str]:
    for pattern in patterns:
        match = re.search(pattern, text, re.I)
        if match:
            return match.group(1).strip().rstrip(".")
    return None


def rank_candidates(notice: NoticeData) -> List[Candidate]:
    candidates: List[Candidate] = []
    text = notice.body_text.lower()
    for url in notice.urls:
        host = (urlparse(url).hostname or "").lower()
        score = 0.5
        source_type = "direct_url"
        evidence = f"url mencionada no aviso: {url}"
        if url.endswith(".pdf"):
            score = 0.99
            source_type = "direct_pdf"
        elif "pncp.gov.br" in host or "gov.br/pncp" in url:
            score = 0.88
            source_type = "pncp"
        elif "bll.org.br" in host:
            score = 0.63
            source_type = "bll"
        elif "licitanet.com.br" in host:
            score = 0.72
            source_type = "licitanet"
        elif host.endswith(".gov.br"):
            score = 0.84 if "edital" in text or "anexo" in text else 0.78
            source_type = "portal_orgao"
        elif any(token in host for token in ["compras", "licit", "transparencia"]):
            score = 0.74
            source_type = "portal_licitacao"
        elif host:
            score = 0.6
        candidates.append(Candidate(url=url, source_type=source_type, confidence=score, evidence=evidence))

    if notice.emails:
        candidates.append(
            Candidate(
                url=f"mailto:{notice.emails[0]}",
                source_type="contact_email",
                confidence=0.3,
                evidence=f"aviso indica retirada por e-mail: {notice.emails[0]}",
            )
        )

    if not candidates and "edital poderá ser retirado" in text:
        candidates.append(
            Candidate(
                url=notice.source_url,
                source_type="manual_review",
                confidence=0.15,
                evidence="aviso menciona retirada do edital sem URL clara",
            )
        )

    candidates.extend(probe_detail_pages(notice))

    unique: Dict[Tuple[str, str], Candidate] = {}
    for candidate in candidates:
        key = (candidate.url, candidate.source_type)
        prev = unique.get(key)
        if prev is None or candidate.confidence > prev.confidence:
            unique[key] = candidate
    return sorted(unique.values(), key=lambda item: item.confidence, reverse=True)


def probe_detail_pages(notice: NoticeData) -> List[Candidate]:
    portal_urls = [
        url for url in notice.urls
        if (urlparse(url).hostname or "").endswith(".gov.br")
    ]
    if not portal_urls:
        return []

    matches: List[Candidate] = []
    process_tokens = build_tokens(notice.process_number)
    auction_tokens = build_tokens(notice.auction_number)
    body_tokens = build_keyword_tokens(notice.body_text)
    for portal_url in portal_urls[:2]:
        try:
            html_text = fetch_html(portal_url)
        except Exception:
            continue
        soup = BeautifulSoup(html_text, "html.parser")
        for anchor in soup.select("a[href]"):
            href = anchor.get("href", "").strip()
            if not href:
                continue
            absolute = urljoin(portal_url, html.unescape(href))
            haystack = normalize_haystack(
                " ".join(
                    [
                        anchor.get_text(" ", strip=True),
                        anchor.get("title", ""),
                        absolute,
                    ]
                )
            )
            score = 0.0
            process_match = any(token and token in haystack for token in process_tokens)
            auction_match = any(token and token in haystack for token in auction_tokens)
            if process_match:
                score += 0.35
            if auction_match:
                score += 0.35
            if "edital" in haystack:
                score += 0.2
            if "licitacao" in haystack or "pregao" in haystack or "concorrencia" in haystack:
                score += 0.15
            if sum(token in haystack for token in body_tokens) >= 2:
                score += 0.15
            if process_match and auction_match:
                score += 0.15
            if score >= 0.45:
                matches.append(
                    Candidate(
                        url=absolute,
                        source_type="portal_detail",
                        confidence=min(score, 0.95),
                        evidence=f"link encontrado no portal do orgao: {portal_url}",
                    )
                )
    return matches


def build_tokens(value: Optional[str]) -> List[str]:
    if not value:
        return []
    compact = re.sub(r"[^0-9a-z]+", "", value.lower())
    spaced = re.sub(r"[^0-9a-z]+", " ", value.lower()).strip()
    dashed = re.sub(r"[^0-9a-z]+", "-", value.lower()).strip("-")
    slashed = re.sub(r"[^0-9a-z]+", "/", value.lower()).strip("/")
    return [token for token in {compact, spaced, dashed, slashed, value.lower()} if token]


def build_keyword_tokens(text: str) -> List[str]:
    lowered = normalize_haystack(text)
    interesting = []
    for token in ["luminaria", "iluminacao", "fotovoltaica", "fotovoltaico", "led", "microgeracao", "solar"]:
        if token in lowered:
            interesting.append(token)
    return interesting


def normalize_haystack(text: str) -> str:
    text = html.unescape(text).lower()
    replacements = {
        "ç": "c",
        "á": "a",
        "à": "a",
        "ã": "a",
        "â": "a",
        "é": "e",
        "ê": "e",
        "í": "i",
        "ó": "o",
        "ô": "o",
        "õ": "o",
        "ú": "u",
    }
    for source, target in replacements.items():
        text = text.replace(source, target)
    return re.sub(r"\s+", " ", text)


def render_notice(notice: NoticeData) -> Dict[str, object]:
    return {
        "source_url": notice.source_url,
        "title": notice.title,
        "publication_date": notice.publication_date,
        "organ": notice.organ,
        "modality": notice.modality,
        "process_number": notice.process_number,
        "auction_number": notice.auction_number,
        "urls_found": notice.urls,
        "emails_found": notice.emails,
        "top_candidate": asdict(notice.candidates[0]) if notice.candidates else None,
        "candidates": [asdict(candidate) for candidate in notice.candidates],
    }


def main() -> int:
    parser = argparse.ArgumentParser(description="Extrai candidatos de edital a partir de um aviso do DOU.")
    parser.add_argument("urls", nargs="+", help="URLs dos avisos do DOU.")
    parser.add_argument("--json", action="store_true", help="Saida em JSON.")
    args = parser.parse_args()

    output = [render_notice(extract_notice(url)) for url in args.urls]
    if args.json:
        print(json.dumps(output, ensure_ascii=False, indent=2))
    else:
        for item in output:
            print(f"AVISO: {item['source_url']}")
            print(f"TITULO: {item['title']}")
            print(f"DATA: {item['publication_date']}")
            print(f"ORGAO: {item['organ']}")
            print(f"PROCESSO: {item['process_number'] or '-'}")
            print(f"LICITACAO: {item['auction_number'] or '-'}")
            top = item["top_candidate"]
            if top:
                print(f"MELHOR_CANDIDATO: {top['url']} [{top['source_type']}] score={top['confidence']}")
            else:
                print("MELHOR_CANDIDATO: -")
            print("CANDIDATOS:")
            for candidate in item["candidates"]:
                print(f"  - {candidate['url']} [{candidate['source_type']}] score={candidate['confidence']}")
            print()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
