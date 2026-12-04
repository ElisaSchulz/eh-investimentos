"""
Funções compartilhadas pelas tarefas mensais.

Mês de referência, pasta de saída e chave da FRED vêm de variáveis de ambiente
quando existem (é assim que o GitHub Actions passa), senão dos valores padrão:

    MES_REFERENCIA   "AAAA-MM". Padrão: mês anterior ao de hoje.
    PASTA_SAIDA      onde gravar os arquivos. Padrão: saidas/AAAA-MM ao lado dos scripts.
    FRED_API_KEY     chave da FRED. Sem ela, o script procura o arquivo chave_fred.txt
                     nesta pasta (o arquivo não vai para o GitHub, está no .gitignore).
"""
import calendar
import os
from datetime import date, timedelta

import pandas as pd

AQUI = os.path.dirname(os.path.abspath(__file__))

MESES_PT = {
    1: "Janeiro", 2: "Fevereiro", 3: "Março", 4: "Abril", 5: "Maio", 6: "Junho",
    7: "Julho", 8: "Agosto", 9: "Setembro", 10: "Outubro", 11: "Novembro", 12: "Dezembro",
}


def mes_referencia(mes=None):
    """Devolve (ano, mes) do mês de referência.

    Ordem: argumento `mes` ("AAAA-MM"), variável MES_REFERENCIA, mês anterior ao de hoje.
    """
    mes = mes or os.environ.get("MES_REFERENCIA") or None
    if mes:
        ano, m = (int(x) for x in mes.split("-"))
        return ano, m
    anterior = date.today().replace(day=1) - timedelta(days=1)
    return anterior.year, anterior.month


def limites_do_mes(ano, mes):
    """Primeiro e último dia do mês (date)."""
    return date(ano, mes, 1), date(ano, mes, calendar.monthrange(ano, mes)[1])


def nome_mes(mes):
    return MESES_PT[mes]


def pasta_saida(ano, mes):
    pasta = os.environ.get("PASTA_SAIDA") or os.path.join(AQUI, "saidas", f"{ano}-{mes:02d}")
    os.makedirs(pasta, exist_ok=True)
    return pasta


def chave_fred():
    chave = os.environ.get("FRED_API_KEY", "").strip()
    if chave:
        return chave
    arquivo = os.path.join(AQUI, "chave_fred.txt")
    if os.path.exists(arquivo):
        with open(arquivo, encoding="utf-8") as f:
            return f.read().strip()
    raise SystemExit(
        "Chave da FRED não encontrada. Crie o arquivo chave_fred.txt nesta pasta com a chave "
        "(uma linha só) ou defina a variável de ambiente FRED_API_KEY."
    )


def ler_csv(nome):
    """Lê uma lista de configuração (CSV separado por ;) desta pasta."""
    return pd.read_csv(os.path.join(AQUI, nome), sep=";", dtype=str, keep_default_na=False)


ARQUIVO_ATIVOS_B3_BUCKET = "config/ativos_b3.txt"


def _ler_lista_b3(texto, nomes=None):
    """Lista de ativos da B3 em texto livre: 'TICKER;nome' por linha ou vários tickers
    na mesma linha separados por TAB, espaço, vírgula (dá para colar o cabeçalho da
    tabela do Excel). Linhas com # são comentário."""
    nomes = nomes or {}
    vistos = {}
    for linha in texto.lstrip("\ufeff").splitlines():
        linha = linha.split("#")[0].strip()
        if not linha or linha.lower().startswith("ticker"):
            continue
        if ";" in linha:
            t, nome = (x.strip() for x in linha.split(";", 1))
            pares = [(t.upper(), nome)]
        else:
            pares = [(t.upper(), None) for t in linha.replace(",", " ").split()]
        for t, nome in pares:
            if t and t not in vistos:
                vistos[t] = nome or nomes.get(t) or t
    return pd.DataFrame({"ticker": list(vistos), "nome": list(vistos.values())})


def carregar_ativos_b3():
    """Ativos da B3 das tarefas: a lista enviada no admin (Listas das tarefas, fica em
    config/ativos_b3.txt no bucket privado) quando existe; senão ativos_b3.csv desta pasta.
    Os nomes que faltarem na lista enviada vêm do ativos_b3.csv (ou ficam com o ticker)."""
    padrao = ler_csv("ativos_b3.csv")
    nomes = dict(zip(padrao["ticker"], padrao["nome"]))
    try:
        import supabase_storage
        if supabase_storage.configurado():
            conteudo = supabase_storage.baixar(ARQUIVO_ATIVOS_B3_BUCKET)
            if conteudo:
                ativos = _ler_lista_b3(conteudo.decode("utf-8", "replace"), nomes)
                if not ativos.empty:
                    print(f"Lista de ativos da B3 do admin ({ARQUIVO_ATIVOS_B3_BUCKET}): {len(ativos)} ativos")
                    return ativos
    except Exception as e:  # sem acesso ao bucket: segue com a lista do repositório
        print(f"Aviso: não consegui ler {ARQUIVO_ATIVOS_B3_BUCKET} ({type(e).__name__}); uso ativos_b3.csv")
    return padrao


def fechamentos_yahoo(ticker, inicio, fim, coluna="Close"):
    """Série diária de fechamento de um ticker do Yahoo, com índice de datas sem fuso.

    `fim` é exclusivo, como no yfinance. Devolve série vazia se o Yahoo não tiver dados.
    """
    import yfinance as yf

    hist = yf.Ticker(ticker).history(start=str(inicio), end=str(fim), interval="1d",
                                     auto_adjust=False)
    if hist.empty:
        return pd.Series(dtype=float, name=ticker)
    if coluna not in hist.columns:
        print(f"Aviso: {coluna} indisponível para {ticker}. Usando Close.")
        coluna = "Close"
    serie = hist[coluna].copy()
    serie.index = pd.to_datetime(serie.index).tz_localize(None).normalize()
    serie = serie[~serie.index.duplicated(keep="last")]
    serie.name = ticker
    return serie
