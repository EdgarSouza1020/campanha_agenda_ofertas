import os

from dotenv import load_dotenv

load_dotenv()  # precisa rodar antes dos imports abaixo, que ja leem variaveis de ambiente

from fastapi import FastAPI, Header, HTTPException

from agente_nomes_campanhas.sincronizar_campanhas import executar_sincronizacao

app = FastAPI(title="Agente de Nomes de Campanhas")


def _verificar_chave(x_api_key: str | None) -> None:
    chave_esperada = os.environ.get("API_KEY")
    if not chave_esperada:
        raise HTTPException(status_code=500, detail="API_KEY nao configurada no servidor")
    if x_api_key != chave_esperada:
        raise HTTPException(status_code=401, detail="API key invalida ou ausente")


@app.get("/saude")
def saude() -> dict:
    return {"status": "ok"}


@app.post("/sincronizar")
def sincronizar(x_api_key: str | None = Header(default=None)) -> dict:
    _verificar_chave(x_api_key)
    resultado = executar_sincronizacao()
    if not resultado["sucesso"]:
        raise HTTPException(status_code=500, detail=resultado["erro"])
    return resultado
