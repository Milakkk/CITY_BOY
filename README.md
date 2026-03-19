# CITY_BOY

Pipeline em Python para prospecção e qualificação automática de licitações nas frentes de energia solar, iluminação esportiva e iluminação cênica permanente.

O projeto coleta editais de múltiplas fontes públicas, enriquece documentos, aplica triagem por IA e gera uma pontuação final orientada por regras de negócio. A versão atual usa o modelo de score `Escopo 20% | Valor 20% | Técnico 40% | Competitividade 20%`.

## Destaques

- Coleta paralela de fontes como PNCP, Portal Compras Públicas e DOU
- Triagem em duas etapas com IA:
  - `IA-1`: valida apenas aderência de escopo
  - `IA-2`: lê documentos/editais, extrai contexto e calcula pontuação
- Heurísticas de capacidade técnica para energia solar e iluminação
- Enriquecimento de documentos com parsing de PDF e busca complementar
- Exportação para CSV e integração opcional com Slack e Pipedrive
- Execução agendada para operação contínua

## Como funciona

1. Coleta editais das fontes configuradas.
2. Deduplica e aplica filtro mecânico por nome/contexto.
3. `IA-1` mantém apenas editais aderentes ao escopo do negócio.
4. O pipeline baixa/enriquece os documentos do edital.
5. `IA-2` consolida informações do edital e o sistema calcula:
   - `Escopo`
   - `Valor`
   - `Técnico`
   - `Competitividade`
6. O filtro final aprova editais com `score_total_edital >= 60`.

## Estrutura

- `main.py`: orquestrador principal do pipeline, score final e integrações
- `citymagno.py`: coleta, enriquecimento e utilitários das fontes
- `dou_edital_crawler.py`: descoberta e priorização de URLs de edital a partir do DOU
- `fetch_bll_licitanet.py`: utilitário de coleta complementar para BLL/Licitanet

## Requisitos

- Python 3.11+
- Chave da OpenAI para a camada de IA
- Credenciais de Slack e Pipedrive apenas se as integrações forem habilitadas

Instalação:

```bash
python3 -m venv .venv
. .venv/bin/activate
pip install -r requirements.txt
cp .env.example .env
```

## Uso

Execução única:

```bash
python main.py --no-schedule --de 18/03/2026 --ate 18/03/2026 --sem-integracoes
```

Modo agendado:

```bash
python main.py --schedule --horario 08:00
```

Execução rápida, sem integrar com Slack/Pipedrive:

```bash
python main.py --no-schedule --rapido --sem-integracoes
```

## Configuração

As variáveis públicas esperadas estão em `.env.example`.

Principais grupos:

- `OPENAI_API_KEY`: obrigatório para triagem e análise de edital por IA
- `CITYBOY_*`: modelos, thresholds e paralelismo
- `SLACK_*`: integrações de notificação
- `PIPEDRIVE_*`: criação de leads e atividades

## Observações de portfólio

Este repositório foi higienizado para publicação pública:

- sem credenciais
- sem arquivos `.env`
- sem logs operacionais
- sem índices internos
- sem CSVs e artefatos gerados

O foco deste repo é mostrar arquitetura, lógica de qualificação, orquestração de pipeline e integração com IA aplicada a editais.
