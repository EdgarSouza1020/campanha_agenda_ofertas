import os
from pathlib import Path

# src/agente_nomes_campanhas/config.py -> sobe 3 niveis para chegar na raiz do projeto
BASE_DIR = Path(__file__).resolve().parents[2]

# No Windows (uso local), usa o caminho de rede \\bi\... por padrao.
# No servidor Linux, o .env sobrescreve essas duas variaveis com o caminho
# onde a pasta de rede foi montada via CIFS (ex.: /mnt/fonte_de_dados/...).
PASTA_VARRER = os.environ.get("PASTA_VARRER", r"\\bi\Fonte de Dados\Agenda Ofertas")
CAMINHO_EDITAR_ARQUIVO = os.environ.get(
    "CAMINHO_EDITAR_ARQUIVO",
    r"\\bi\Fonte de Dados\dimensao_publica\dim_campanha_precificacao.xlsx",
)
COLUNA = "NOME"

# Algumas planilhas vem com o titulo da coluna NOME vazio, mas o valor sempre
# cai na mesma posicao (coluna O = 15ª, contando a partir de 1). Se o cabecalho
# "NOME" nao for encontrado, usa essa posicao como fallback. Deixe None para
# desativar o fallback.
COLUNA_INDICE_FALLBACK = 15

# Nomes das colunas na planilha de CAMINHO_EDITAR_ARQUIVO.
COLUNA_CAMPANHA_MAP = "campanha_map"
COLUNA_CAMPANHA = "campanha"
COLUNA_ID_CAMPANHA = "id_campanha"

# Nome da planilha (aba) a editar dentro de CAMINHO_EDITAR_ARQUIVO.
# Deixe None para usar a planilha ativa do arquivo.
PLANILHA_BASE = None

PASTA_LOGS = BASE_DIR / "logs"

# Se True, apenas loga o que seria feito, sem gravar nada em CAMINHO_EDITAR_ARQUIVO.
# Padrao seguro (True); defina MODO_SIMULACAO=false no .env para gravar de verdade.
MODO_SIMULACAO = os.environ.get("MODO_SIMULACAO", "true").strip().lower() == "true"
