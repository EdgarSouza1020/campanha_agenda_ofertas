# Agente de Nomes de Campanhas

Varre os arquivos CSV de uma pasta de "Agenda de Ofertas", extrai os nomes distintos de
campanha e sincroniza com a planilha `dim_campanha_precificacao.xlsx`, adicionando apenas
os nomes que ainda não existem na base.

## Estrutura do projeto

```
agente_nomes_campanhas/
├── src/agente_nomes_campanhas/   # código-fonte (pacote Python)
│   ├── config.py                 # caminhos e parâmetros configuráveis
│   ├── sincronizar_campanhas.py  # lógica principal
│   └── api.py                    # API HTTP (FastAPI) usada pelo n8n
├── tests/                        # testes automatizados (pytest)
├── docs/                         # documentação detalhada (deploy, arquitetura)
├── logs/                         # logs gerados em cada execução (não versionado)
├── .env                          # segredos locais (não versionado, ver .env.example)
└── pyproject.toml                # metadados e dependências do projeto
```

## Instalação (ambiente de desenvolvimento)

Requer Python 3.11+.

```bash
python -m venv .venv
.venv\Scripts\activate        # Windows
# source .venv/bin/activate   # Linux/macOS

pip install -e ".[dev]"
```

O `-e` ("editable") instala o projeto em modo edição: qualquer alteração no código dentro de
`src/` já reflete imediatamente, sem precisar reinstalar.

## Configuração

Os parâmetros ficam em [`src/agente_nomes_campanhas/config.py`](src/agente_nomes_campanhas/config.py):

- `PASTA_VARRER`: pasta com os arquivos `.csv` a serem varridos.
- `CAMINHO_EDITAR_ARQUIVO`: planilha `.xlsx` que recebe os nomes novos.
- `MODO_SIMULACAO`: quando `True`, roda tudo sem gravar nada (útil para testar).

## Executando

```bash
sincronizar-campanhas
```

(Esse comando fica disponível depois do `pip install -e .`. Alternativamente:
`python -m agente_nomes_campanhas.sincronizar_campanhas`.)

Os logs de cada execução ficam em `logs/AAAA-MM-DD.log`, junto com listas em texto dos
nomes distintos encontrados e dos nomes novos adicionados.

## API (usada pelo n8n)

Copie `.env.example` para `.env` e defina uma `API_KEY` (qualquer texto secreto). Depois:

```bash
uvicorn agente_nomes_campanhas.api:app --host 0.0.0.0 --port 8000
```

- `GET /saude` → verifica se o serviço está no ar.
- `POST /sincronizar` (com o cabeçalho `X-API-Key: <sua chave>`) → dispara a sincronização e
  devolve um resumo em JSON.

## Testes

```bash
pytest
```

## Documentação adicional

Ver a pasta [`docs/`](docs/) para detalhes de deploy (Docker, mount de rede, integração com n8n).
