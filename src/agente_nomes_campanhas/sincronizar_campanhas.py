import csv
import logging
import sys
from datetime import datetime
from pathlib import Path
from typing import Iterator

import openpyxl

from agente_nomes_campanhas.config import (
    CAMINHO_EDITAR_ARQUIVO,
    COLUNA,
    COLUNA_CAMPANHA,
    COLUNA_CAMPANHA_MAP,
    COLUNA_ID_CAMPANHA,
    COLUNA_INDICE_FALLBACK,
    MODO_SIMULACAO,
    PASTA_LOGS,
    PASTA_VARRER,
    PLANILHA_BASE,
)

CODIFICACOES_TENTATIVAS = ("utf-8-sig", "cp1252", "latin-1")


def configurar_log() -> logging.Logger:
    PASTA_LOGS.mkdir(parents=True, exist_ok=True)

    logger = logging.getLogger("sincronizar_campanhas")
    logger.setLevel(logging.INFO)
    logger.handlers.clear()

    formato = logging.Formatter("%(asctime)s [%(levelname)s] %(message)s")

    arquivo_log = PASTA_LOGS / ("%s.log" % datetime.now().strftime("%Y-%m-%d"))
    handler_arquivo = logging.FileHandler(arquivo_log, encoding="utf-8")
    handler_arquivo.setFormatter(formato)
    logger.addHandler(handler_arquivo)

    handler_console = logging.StreamHandler(sys.stdout)
    handler_console.setFormatter(formato)
    logger.addHandler(handler_console)

    return logger


def _salvar_lista(itens, caminho: Path, logger: logging.Logger, descricao: str) -> None:
    caminho.parent.mkdir(parents=True, exist_ok=True)
    with open(caminho, "w", encoding="utf-8") as arquivo:
        for item in sorted(itens):
            arquivo.write(item + "\n")
    logger.info("Lista de %s (%d) salva em %s", descricao, len(itens), caminho)


def _ler_texto(caminho: Path) -> str:
    ultimo_erro = None
    for codificacao in CODIFICACOES_TENTATIVAS:
        try:
            return caminho.read_text(encoding=codificacao)
        except UnicodeDecodeError as exc:
            ultimo_erro = exc
    raise ultimo_erro


def _extrair_valores_coluna(
    caminho: Path, coluna: str, indice_fallback: int, logger: logging.Logger
) -> Iterator[str]:
    conteudo = _ler_texto(caminho)

    try:
        delimitador = csv.Sniffer().sniff(conteudo[:4096], delimiters=";,\t|").delimiter
    except csv.Error:
        delimitador = ";"

    leitor = csv.reader(conteudo.splitlines(), delimiter=delimitador)
    cabecalho = next(leitor, None)
    if cabecalho is None:
        return

    indice = next(
        (i for i, v in enumerate(cabecalho) if v is not None and str(v).strip().upper() == coluna.upper()),
        None,
    )

    if indice is None and indice_fallback is not None:
        posicao = indice_fallback - 1
        if 0 <= posicao < len(cabecalho):
            indice = posicao
            logger.warning(
                "Coluna '%s' nao encontrada em '%s'; usando a coluna %d (fallback) pela posicao",
                coluna,
                caminho.name,
                indice_fallback,
            )

    if indice is None:
        return

    for linha in leitor:
        if indice >= len(linha):
            continue
        valor = linha[indice]
        if valor is None:
            continue
        texto = str(valor).strip()
        if texto:
            yield texto


def coletar_nomes_distintos(
    pasta: Path, coluna: str, indice_fallback: int, logger: logging.Logger
) -> set:
    nomes: set = set()
    arquivos = sorted(pasta.glob("*.csv"))
    logger.info("Encontrados %d arquivo(s) .csv em %s", len(arquivos), pasta)

    for arquivo in arquivos:
        try:
            encontrados = list(_extrair_valores_coluna(arquivo, coluna, indice_fallback, logger))
        except Exception as exc:  # pylint: disable=broad-except
            logger.error("Falha ao ler '%s': %s", arquivo.name, exc)
            continue

        if not encontrados:
            logger.warning("Coluna '%s' nao encontrada ou vazia em '%s'", coluna, arquivo.name)
            continue

        nomes.update(encontrados)

    logger.info("Total de nomes distintos coletados: %d", len(nomes))
    return nomes


def atualizar_base(nomes_encontrados: set, caminho_base: Path, logger: logging.Logger) -> tuple:
    wb = openpyxl.load_workbook(caminho_base)
    ws = wb[PLANILHA_BASE] if PLANILHA_BASE else wb.active

    # Le tambem em modo "so valores" (data_only=True): se campanha/campanha_map
    # tiver formula (ex.: uma coluna espelhando a outra), ws normal devolveria o
    # texto da formula ("=C2") em vez do valor calculado, fazendo tudo parecer novo.
    wb_valores = openpyxl.load_workbook(caminho_base, data_only=True)
    ws_valores = wb_valores[PLANILHA_BASE] if PLANILHA_BASE else wb_valores.active

    cabecalho = {
        str(celula.value).strip().lower(): indice
        for indice, celula in enumerate(ws[1], start=1)
        if celula.value is not None
    }

    obrigatorias = {
        COLUNA_CAMPANHA_MAP.lower(): COLUNA_CAMPANHA_MAP,
        COLUNA_CAMPANHA.lower(): COLUNA_CAMPANHA,
        COLUNA_ID_CAMPANHA.lower(): COLUNA_ID_CAMPANHA,
    }
    faltando = [nome_original for chave, nome_original in obrigatorias.items() if chave not in cabecalho]
    if faltando:
        raise ValueError("Colunas obrigatorias nao encontradas na base: %s" % faltando)

    col_campanha_map = cabecalho[COLUNA_CAMPANHA_MAP.lower()]
    col_campanha = cabecalho[COLUNA_CAMPANHA.lower()]
    col_id = cabecalho[COLUNA_ID_CAMPANHA.lower()]

    existentes = set()
    ultimo_id = 0
    for linha in ws_valores.iter_rows(min_row=2):
        for col in (col_campanha, col_campanha_map):
            valor = linha[col - 1].value
            if valor is not None:
                existentes.add(str(valor).strip())

        valor_id = linha[col_id - 1].value
        if isinstance(valor_id, (int, float)):
            ultimo_id = max(ultimo_id, int(valor_id))

    novos = sorted(nome for nome in nomes_encontrados if nome not in existentes)

    if not novos:
        logger.info("Nenhum nome novo encontrado. Base ja esta atualizada.")
        return 0, novos

    logger.info("Novo(s) nome(s) a adicionar (%d): %s", len(novos), novos)

    if MODO_SIMULACAO:
        logger.info("MODO_SIMULACAO ativo: nenhuma alteracao sera gravada.")
        return len(novos), novos

    total_colunas = ws.max_column
    for nome in novos:
        ultimo_id += 1
        linha_nova = [None] * total_colunas
        linha_nova[col_campanha_map - 1] = nome
        linha_nova[col_campanha - 1] = nome
        linha_nova[col_id - 1] = ultimo_id
        ws.append(linha_nova)
        logger.info("Adicionado: '%s' (id_campanha=%d)", nome, ultimo_id)

    wb.save(caminho_base)
    logger.info("Base salva com %d novo(s) registro(s).", len(novos))
    return len(novos), novos


def executar_sincronizacao() -> dict:
    """Roda a sincronizacao completa e devolve um resumo do resultado.

    Usado tanto pelo `main()` (linha de comando) quanto pelo endpoint da API,
    para as duas formas de disparo compartilharem a mesma logica.
    """
    logger = configurar_log()
    logger.info("=== Iniciando sincronizacao de campanhas ===")

    pasta = Path(PASTA_VARRER)
    caminho_base = Path(CAMINHO_EDITAR_ARQUIVO)

    if not pasta.is_dir():
        erro = "Pasta nao encontrada ou inacessivel: %s" % pasta
        logger.error(erro)
        return {"sucesso": False, "erro": erro}
    if not caminho_base.is_file():
        erro = "Arquivo base nao encontrado ou inacessivel: %s" % caminho_base
        logger.error(erro)
        return {"sucesso": False, "erro": erro}

    data_hoje = datetime.now().strftime("%Y-%m-%d")

    try:
        nomes = coletar_nomes_distintos(pasta, COLUNA, COLUNA_INDICE_FALLBACK, logger)
        _salvar_lista(
            nomes,
            PASTA_LOGS / ("nomes_distintos_%s.txt" % data_hoje),
            logger,
            "nomes distintos encontrados na varredura",
        )

        total_novos, novos = atualizar_base(nomes, caminho_base, logger)
        _salvar_lista(
            novos,
            PASTA_LOGS / ("nomes_novos_%s.txt" % data_hoje),
            logger,
            "nomes que nao estavam na base",
        )
        return {
            "sucesso": True,
            "total_nomes_distintos": len(nomes),
            "total_novos": total_novos,
            "novos": novos,
        }
    except Exception as exc:  # pylint: disable=broad-except
        logger.exception("Erro inesperado durante a execucao")
        return {"sucesso": False, "erro": str(exc)}
    finally:
        logger.info("=== Fim da execucao ===")


def main() -> None:
    executar_sincronizacao()


if __name__ == "__main__":
    main()
