#!/usr/bin/env python3
import argparse
import csv
import json
import os
from datetime import datetime, timedelta

import citymagno as core


def parse_date(value: str) -> datetime:
    return datetime.strptime(value, "%d/%m/%Y")


def main() -> int:
    parser = argparse.ArgumentParser(description="Busca licitações relevantes na BLL e Licitanet.")
    parser.add_argument("--de", dest="data_de", help="Data inicial DD/MM/AAAA")
    parser.add_argument("--ate", dest="data_ate", help="Data final DD/MM/AAAA")
    parser.add_argument("--fonte", choices=["todas", "bll", "licitanet"], default="todas")
    parser.add_argument("--json", action="store_true", help="Saída em JSON")
    parser.add_argument("--csv", dest="csv_path", help="Salvar resultado em CSV")
    parser.add_argument("--enriquecer", action="store_true", help="Coletar texto/documentos dos editais quando possível")
    parser.add_argument("--bll-max-items", type=int, default=None, help="Quantidade máxima de processos públicos da BLL para inspecionar")
    args = parser.parse_args()

    hoje = datetime.now()
    ontem = hoje - timedelta(days=1)
    data_ini = parse_date(args.data_de) if args.data_de else ontem
    data_ini = data_ini.replace(hour=0, minute=0, second=0, microsecond=0)
    data_fim = parse_date(args.data_ate) if args.data_ate else data_ini
    data_fim = data_fim.replace(hour=23, minute=59, second=59, microsecond=0)

    resultados = []
    if args.fonte in {"todas", "licitanet"}:
        resultados.extend(core.fetch_licitanet(data_ini, data_fim))
    if args.fonte in {"todas", "bll"}:
        if args.bll_max_items:
            core.BLL_MAX_ITEMS = max(1, int(args.bll_max_items))
        resultados.extend(core.fetch_bll(data_ini, data_fim))

    if args.enriquecer and resultados:
        core.enriquecer_editais(resultados)

    resultados = core.dedup_e_filtrar(resultados, filtrar_valor=False)

    if args.csv_path:
        csv_columns = [
            "fonte", "tipo_busca", "termo_encontrado", "titulo", "orgao",
            "local_uf", "objeto", "valor", "data_publicacao",
            "data_fim_propostas", "link", "modalidade", "id_externo",
            "document_names", "document_links", "required_documents",
            "edital_fonte", "edital_texto", "raw_portal_payload",
        ]
        os.makedirs(os.path.dirname(args.csv_path) or ".", exist_ok=True)
        with open(args.csv_path, "w", newline="", encoding="utf-8") as fp:
            writer = csv.DictWriter(fp, fieldnames=csv_columns)
            writer.writeheader()
            for row in resultados:
                writer.writerow({key: row.get(key, "") for key in csv_columns})

    if args.json:
        print(json.dumps(resultados, ensure_ascii=False, indent=2))
    else:
        for row in resultados:
            print(
                f"{row.get('fonte')} | {row.get('data_publicacao')} | "
                f"{row.get('orgao')} | {row.get('titulo')} | {row.get('link')}"
            )
        print(f"\nTotal: {len(resultados)}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
