# =============================================================================
# financeiro_pupar.py — PUPar por ticker em estoque numa data (FI → B3)
# -----------------------------------------------------------------------------
# Demanda PONTUAL e AVULSA. Arquivo ÚNICO e self-contained: só depende de
# pandas + pyarrow (para ler .parquet) e da biblioteca padrão. NÃO importa a
# calc nem o apis.py — o cliente de API (FI Analytics → B3 → bondbuilder) está
# embutido aqui, para "baixar e rodar" no banco.
#
# O que faz:
#   1. Lê um .parquet com (pelo menos) as colunas "Ticker" e "Data Estoque".
#   2. Filtra as linhas cujo "Data Estoque" == data de execução (hoje, por padrão).
#   3. Para cada ticker em estoque nessa data, busca o PUPar na data:
#         - tenta a FI Analytics primeiro, depois a B3 (e o bondbuilder da FI);
#         - em cada fonte CHUTA a escala do PU (1000 → 100 → 1) e usa a primeira
#           chamada que retornar. O PUPar NÃO depende do PU informado (é intrínseco
#           ao papel na data); o chute de escala serve só para não tomar erro por
#           PU fora de escala.
#   4. Se houver uma coluna de quantidade/estoque, calcula Financeiro = PUPar × qtde.
#   5. Grava o resultado (.xlsx ou .csv) e imprime um resumo.
#
# CREDENCIAIS E PROXY (banco): lidos de variáveis de ambiente, com fallback num
# arquivo .env (formato CHAVE=valor). Variáveis:
#   token_calc_b3, token_fianalytics, user_fianalytics   (segredos das APIs)
#   proxy_http, proxy_https  (URL completa http://USUARIO:SENHA@HOST:PORTA)
# Sem as env vars de proxy → conexão direta. O caminho do .env pode vir de
# --env ou da env var CALCRF_ENV; por padrão tenta um .env ao lado do script.
#
# Rodar:
#   python financeiro_pupar.py CAMINHO.parquet [--data AAAA-MM-DD] [--qtde COLUNA]
#          [--saida CAMINHO.xlsx] [--sem-bb] [--env CAMINHO.env] [--diag]
# =============================================================================

import os
import re
import sys
import json
import time
import base64
import argparse
import http.client
import urllib.request
import urllib.error
from urllib.parse import urlparse, unquote
from datetime import date, datetime

import pandas as pd

# Console do banco costuma ser cp1252; força UTF-8 na saída p/ não quebrar em
# acentos/símbolos (não altera o conteúdo do .xlsx/.csv, só o print).
for _fluxo in (sys.stdout, sys.stderr):
    try:
        _fluxo.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass

# ─── endpoints / parâmetros ──────────────────────────────────────────────────
B3_BASE      = "https://api.calculadorarendafixa.com.br"
FI_BASE      = "https://endpoint.fi-analytics.com.br"
FI_DEB_PATH  = "/deb/debenturecalculator"
FI_CR_PATH   = "/cr/cricracalculator"
FI_BB_PATH       = "/bb/bondbuildercalculator"
FI_BB_BONDS_PATH = "/bb/bondbuildercalculator/getuserbonds"
TIMEOUT_SEG  = 8
COOLDOWN_SEG = 20   # circuit-breaker: base que caiu por rede fica de molho

ESCALAS_PU = (1000.0, 100.0, 1.0)   # escalas de PU tentadas, em ordem

# Nomes das env vars (banco) e das chaves equivalentes no .env (dev).
ENV_TOKEN_B3, ARQ_TOKEN_B3 = "token_calc_b3", "B3_CALC_TOKEN"
ENV_KEY_FI,   ARQ_KEY_FI   = "token_fianalytics", "FIANALYTICS_API_KEY"
ENV_USER_FI,  ARQ_USER_FI  = "user_fianalytics", "FIANALYTICS_USER"
ENV_PROXY_HTTP  = "proxy_http"
ENV_PROXY_HTTPS = "proxy_https"


# ─── credenciais (.env opcional) ─────────────────────────────────────────────
_credArquivo: dict = {}


def CarregarEnv(caminhoEnv):
    """Carrega um .env (CHAVE=valor) em _credArquivo. Silencioso se ausente."""
    global _credArquivo
    if not caminhoEnv:
        return
    try:
        with open(caminhoEnv, encoding="utf-8") as arquivo:
            for linha in arquivo:
                linha = linha.strip()
                if "=" in linha and not linha.startswith("#"):
                    chave, valor = linha.split("=", 1)
                    _credArquivo[chave.strip()] = valor.strip()
    except OSError:
        pass


def _Cred(nomeEnv, chaveArquivo):
    """Segredo: env var primeiro (banco), .env como fallback (dev)."""
    return os.getenv(nomeEnv) or _credArquivo.get(chaveArquivo)


# ─── proxy / rede ────────────────────────────────────────────────────────────
def _ConstruirOpener():
    """Opener urllib com o proxy das env vars; sem elas → conexão direta."""
    proxies = {}
    if os.getenv(ENV_PROXY_HTTP):
        proxies["http"] = os.getenv(ENV_PROXY_HTTP)
    if os.getenv(ENV_PROXY_HTTPS):
        proxies["https"] = os.getenv(ENV_PROXY_HTTPS)
    return urllib.request.build_opener(urllib.request.ProxyHandler(proxies))


_opener = _ConstruirOpener()
_indisponivel: dict = {}   # base -> monotonic() de quando caiu


def _EmCooldown(base):
    ts = _indisponivel.get(base)
    return ts is not None and (time.monotonic() - ts) < COOLDOWN_SEG


def _Abrir(req, base):
    """Abre a requisição respeitando o circuit-breaker da base.
    Erro de REDE derruba a base por COOLDOWN_SEG; HTTPError (servidor respondeu) não."""
    if _EmCooldown(base):
        raise urllib.error.URLError(f"{base} em cooldown")
    try:
        resp = _opener.open(req, timeout=TIMEOUT_SEG)
    except urllib.error.HTTPError:
        raise
    except Exception:
        _indisponivel[base] = time.monotonic()
        raise
    _indisponivel.pop(base, None)
    return resp


def _Norm(valor):
    """Remove ruído de float (6.4618000001 → 6.4618)."""
    return float(f"{float(valor):.10g}")


# ─── B3 Calculator ───────────────────────────────────────────────────────────
_tokenB3 = None


def _LoginB3():
    token = _Cred(ENV_TOKEN_B3, ARQ_TOKEN_B3)
    if not token:
        return None
    try:
        corpo = json.dumps({"token": token}).encode()
        req = urllib.request.Request(f"{B3_BASE}/login", data=corpo,
                                     headers={"Content-Type": "application/json"}, method="POST")
        with _Abrir(req, B3_BASE) as resp:
            return json.loads(resp.read().decode()).get("Authorization")
    except Exception:
        return None


def _ObterTokenB3():
    global _tokenB3
    if _tokenB3 is None:
        _tokenB3 = _LoginB3()
    return _tokenB3


def _GetB3(url):
    """GET autenticado; em 401 renova o token e tenta 1x mais. dict ou None."""
    global _tokenB3
    for tentativa in range(2):
        token = _ObterTokenB3()
        if token is None:
            return None
        try:
            req = urllib.request.Request(url, headers={"Authorization": token}, method="GET")
            with _Abrir(req, B3_BASE) as resp:
                return json.loads(resp.read().decode())
        except urllib.error.HTTPError as erro:
            if erro.code == 401 and tentativa == 0:
                _tokenB3 = None
                continue
            return None
        except Exception:
            return None
    return None


_RE_NTNB = re.compile(r"^NTN-?B\s*(\d{2})$")
_RE_NTNF = re.compile(r"^NTN-?F\s*(\d{2})$")


def _NormalizarTicker(ticker):
    """NTN-B/NTN-F amigável → código CETIP da B3. Demais passam inalterados."""
    t = str(ticker).upper().strip()
    m = _RE_NTNB.match(t)
    if m:
        ano = 2000 + int(m.group(1))
        return f"760199{ano}{'0815' if ano % 2 == 0 else '0515'}"
    m = _RE_NTNF.match(t)
    if m:
        return f"950199{2000 + int(m.group(1))}0101"
    return t


# ─── FI Analytics (/deb, /cr) ────────────────────────────────────────────────
def _PostFi(corpo, path):
    """POST num endpoint FI (resposta double-encoded). dict ou None."""
    chave = _Cred(ENV_KEY_FI, ARQ_KEY_FI)
    if not chave:
        return None
    try:
        req = urllib.request.Request(
            f"{FI_BASE}{path}", data=json.dumps(corpo).encode(),
            headers={"Content-Type": "application/json; charset=utf-8", "x-api-key": chave},
            method="POST")
        with _Abrir(req, FI_BASE) as resp:
            externo = json.loads(resp.read().decode())
        return json.loads(externo) if isinstance(externo, str) else externo
    except Exception:
        return None


def _PostFiAuto(corpo):
    """Tenta debênture; se não for (CRI/CRA), tenta o endpoint de CRI/CRA."""
    for path in (FI_DEB_PATH, FI_CR_PATH):
        dados = _PostFi(corpo, path)
        if isinstance(dados, dict) and (
            dados.get("m2m") is not None or dados.get("m2mRate") is not None
        ):
            return dados
    return None


# ─── FI Analytics — bondbuilder (papéis fora de /deb e /cr) ──────────────────
_userBonds = None
_userBondsBuscado = False


def _PostFiRaw(path, corpo):
    """POST FI via http.client (preserva 'x-api-key' minúsculo; suporta proxy CONNECT)."""
    chave = _Cred(ENV_KEY_FI, ARQ_KEY_FI)
    if not chave or _EmCooldown(FI_BASE):
        return None
    corpoBytes = json.dumps(corpo).encode()
    headers = {"content-type": "application/json; charset=utf-8", "x-api-key": chave}
    host = urlparse(FI_BASE).hostname
    proxy = os.getenv(ENV_PROXY_HTTPS)
    conn = None
    try:
        if proxy:
            p = urlparse(proxy)
            conn = http.client.HTTPSConnection(p.hostname, p.port or 8080, timeout=TIMEOUT_SEG)
            tunel = {}
            if p.username:
                cred = f"{unquote(p.username)}:{unquote(p.password or '')}"
                tunel["Proxy-Authorization"] = "Basic " + base64.b64encode(cred.encode()).decode()
            conn.set_tunnel(host, 443, tunel)
        else:
            conn = http.client.HTTPSConnection(host, 443, timeout=TIMEOUT_SEG)
        conn.request("POST", path, body=corpoBytes, headers=headers)
        resp = conn.getresponse()
        raw, status = resp.read().decode(), resp.status
    except Exception:
        _indisponivel[FI_BASE] = time.monotonic()
        return None
    finally:
        if conn is not None:
            conn.close()
    _indisponivel.pop(FI_BASE, None)
    if status >= 400:
        return None
    try:
        externo = json.loads(raw)
        return json.loads(externo) if isinstance(externo, str) else externo
    except Exception:
        return None


def _ObterBonds():
    global _userBonds, _userBondsBuscado
    if _userBondsBuscado:
        return _userBonds
    _userBondsBuscado = True
    email = _Cred(ENV_USER_FI, ARQ_USER_FI)
    if email:
        dados = _PostFiRaw(FI_BB_BONDS_PATH, {"user_email": email, "get_company_bonds": "1"})
        if isinstance(dados, dict):
            dados = dados.get("data") or dados.get("bonds")
        if isinstance(dados, list):
            _userBonds = dados
    return _userBonds


def _AcharDocId(ticker):
    bonds = _ObterBonds()
    if not bonds:
        return None
    alvo = str(ticker).upper().strip()
    for b in bonds:
        if str(b.get("bond_name", "")).upper().strip() == alvo:
            return b.get("_id")
    return None


def _BbOk(dados):
    return isinstance(dados, dict) and dados.get("statusCode") in (200, None)


# ─── busca do PUPar (FI → B3 → bondbuilder), chutando a escala do PU ─────────
def _PuparFi(ticker, dataIso, pu):
    dados = _PostFiAuto({"ticker": ticker, "date": dataIso, "pu": float(pu)})
    if isinstance(dados, dict):
        valor = dados.get("currentNotionalPlusAccruedInterest")
        if valor is not None and float(valor) > 0:
            return float(valor)
    return None


def _PuparB3(ticker, dataIso, pu):
    tk = _NormalizarTicker(ticker)
    dados = _GetB3(f"{B3_BASE}/calcYield/{tk}/{dataIso}/{_Norm(pu)}")
    if isinstance(dados, dict):
        valor = dados.get("PUPar")
        if valor is not None and float(valor) > 0:
            return float(valor)
    return None


def _PuparBb(ticker, dataIso, pu):
    docId = _AcharDocId(ticker)
    if not docId:
        return None
    dados = _PostFiRaw(FI_BB_PATH, {"doc_id": docId, "date": dataIso, "pu": float(pu)})
    if _BbOk(dados):
        valor = dados.get("currentNotionalPlusAccruedInterest")
        if valor is not None and float(valor) > 0:
            return float(valor)
    return None


def ObterPupar(ticker, dataIso, usarBb=True):
    """PUPar na data chutando o PU (1000->100->1). Ordem: toda a FI Analytics
    primeiro (deb/cr + bondbuilder) e só depois a B3 — o bondbuilder é FI, então
    entra antes da B3. Retorna (pupar, fonte, puUsado) ou (None, None, None)."""
    fontes = [("fi", _PuparFi)]
    if usarBb:
        fontes.append(("bb", _PuparBb))   # bondbuilder é FI: antes da B3
    fontes.append(("b3", _PuparB3))
    for nomeFonte, funcao in fontes:
        for pu in ESCALAS_PU:
            try:
                pupar = funcao(ticker, dataIso, pu)
            except Exception:
                pupar = None
            if pupar is not None:
                return pupar, nomeFonte, pu
    return None, None, None


# ─── leitura/normalização do parquet ─────────────────────────────────────────
def _AcharColuna(colunas, exato, palavras):
    porNome = {str(c).strip().lower(): c for c in colunas}
    if exato.lower() in porNome:
        return porNome[exato.lower()]
    for c in colunas:
        nome = str(c).strip().lower()
        if all(p in nome for p in palavras):
            return c
    return None


def _DetectarColunaQtde(df, colData, colTicker):
    candidatos = ("estoque", "quantidade", "qtde", "qtd", "posicao", "posição", "nominal")
    for c in df.columns:
        if c in (colData, colTicker):
            continue
        nome = str(c).strip().lower()
        if any(p in nome for p in candidatos) and pd.api.types.is_numeric_dtype(df[c]):
            return c
    return None


def Executar(caminhoParquet, dataAlvo, colQtde=None, caminhoSaida=None, usarBb=True):
    df = pd.read_parquet(caminhoParquet)

    colTicker = _AcharColuna(df.columns, "Ticker", ["ticker"])
    colData = _AcharColuna(df.columns, "Data Estoque", ["data", "estoque"])
    if colTicker is None or colData is None:
        raise SystemExit(
            f"Não achei as colunas esperadas. Ticker={colTicker!r}, "
            f"Data Estoque={colData!r}. Colunas do arquivo: {list(df.columns)}")

    datasNorm = pd.to_datetime(df[colData], errors="coerce").dt.date
    filtro = df[datasNorm == dataAlvo].copy()

    if filtro.empty:
        disponiveis = sorted({d for d in datasNorm.dropna().unique()})
        raise SystemExit(
            f"Nenhuma linha com {colData} == {dataAlvo:%Y-%m-%d}.\n"
            f"Datas disponíveis (últimas): "
            f"{[d.strftime('%Y-%m-%d') for d in disponiveis][-10:]}")

    dataIso = dataAlvo.strftime("%Y-%m-%d")
    tickers = sorted({str(t).strip() for t in filtro[colTicker].dropna()})
    print(f"[{dataIso}] {len(filtro)} linha(s) em estoque, {len(tickers)} ticker(s) único(s).\n")

    cache = {}
    for i, tk in enumerate(tickers, 1):
        pupar, fonte, pu = ObterPupar(tk, dataIso, usarBb=usarBb)
        cache[tk] = (pupar, fonte, pu)
        status = (f"PUPar={pupar:.6f} (fonte={fonte}, PU chute={pu:g})"
                  if pupar else "SEM PUPAR (nenhuma fonte respondeu)")
        print(f"  {i:>3}/{len(tickers)}  {tk:<16} {status}")

    chave = filtro[colTicker].astype(str).str.strip()
    filtro["PUPar"] = chave.map(lambda t: cache.get(t, (None,))[0])
    filtro["FontePUPar"] = chave.map(lambda t: cache.get(t, (None, None))[1])
    filtro["PUChute"] = chave.map(lambda t: cache.get(t, (None, None, None))[2])

    if colQtde is None:
        colQtde = _DetectarColunaQtde(filtro, colData, colTicker)
    if colQtde is not None and colQtde in filtro.columns:
        filtro["Financeiro"] = filtro["PUPar"] * pd.to_numeric(filtro[colQtde], errors="coerce")
        print(f"\nFinanceiro calculado como PUPar × '{colQtde}'.")
    else:
        print("\nSem coluna de quantidade detectada — só PUPar (use --qtde COLUNA p/ o financeiro).")

    if caminhoSaida is None:
        base = os.path.splitext(os.path.basename(caminhoParquet))[0]
        caminhoSaida = os.path.join(os.path.dirname(os.path.abspath(caminhoParquet)),
                                    f"{base}_pupar_{dataAlvo:%Y%m%d}.xlsx")
    if caminhoSaida.lower().endswith(".csv"):
        filtro.to_csv(caminhoSaida, index=False, sep=";", decimal=",", encoding="utf-8-sig")
    else:
        filtro.to_excel(caminhoSaida, index=False)

    faltando = sum(1 for v in cache.values() if v[0] is None)
    print(f"\nOK. {len(tickers) - faltando}/{len(tickers)} ticker(s) precificados.")
    if faltando:
        print(f"Sem PUPar ({faltando}): {[t for t, v in cache.items() if v[0] is None]}")
    if "Financeiro" in filtro.columns:
        print(f"Financeiro total (linhas com PUPar): {filtro['Financeiro'].sum():,.2f}")
    print(f"Arquivo gerado: {caminhoSaida}")
    return caminhoSaida


def Diagnostico(dataIso=None):
    """Imprime estado de proxy/credenciais e testa uma chamada em cada fonte."""
    dataIso = dataIso or date.today().strftime("%Y-%m-%d")
    print("== DIAGNÓSTICO ==")
    print(f"  proxy_https : {'DEFINIDO' if os.getenv(ENV_PROXY_HTTPS) else '(vazio -> conexao direta)'}")
    print(f"  proxy_http  : {'DEFINIDO' if os.getenv(ENV_PROXY_HTTP) else '(vazio -> conexao direta)'}")
    print(f"  token B3    : {'ok' if _Cred(ENV_TOKEN_B3, ARQ_TOKEN_B3) else 'AUSENTE'}")
    print(f"  chave FI    : {'ok' if _Cred(ENV_KEY_FI, ARQ_KEY_FI) else 'AUSENTE'}")
    print(f"  user FI     : {'ok' if _Cred(ENV_USER_FI, ARQ_USER_FI) else 'AUSENTE'}")
    print(f"  login B3    : {'ok' if _LoginB3() else 'FALHOU'}")
    fi = _PostFiAuto({"ticker": "FGEN13", "date": dataIso, "pu": 1000.0})
    print(f"  teste FI    : {'ok' if isinstance(fi, dict) and fi.get('m2m') else 'sem resposta'}")


def _ParsearData(texto):
    return datetime.strptime(texto, "%Y-%m-%d").date()


def main():
    parser = argparse.ArgumentParser(
        description="PUPar (FI→B3) por ticker em estoque numa data, a partir de um .parquet.")
    parser.add_argument("parquet", nargs="?", help="Caminho do .parquet (colunas Ticker e Data Estoque).")
    parser.add_argument("--data", type=_ParsearData, default=date.today(),
                        help="Data do estoque/PUPar (AAAA-MM-DD). Padrão: hoje.")
    parser.add_argument("--qtde", default=None,
                        help="Coluna de quantidade p/ o financeiro (auto-detecta se omitido).")
    parser.add_argument("--saida", default=None, help="Saída (.xlsx ou .csv). Padrão: ao lado do parquet.")
    parser.add_argument("--sem-bb", action="store_true", help="Não usar o fallback bondbuilder.")
    parser.add_argument("--env", default=None, help="Caminho de um .env com as credenciais (fallback).")
    parser.add_argument("--diag", action="store_true", help="Só diagnóstico de proxy/credenciais e sai.")
    args = parser.parse_args()

    # .env: --env → CALCRF_ENV → .env ao lado do script (todos opcionais).
    caminhoEnv = args.env or os.getenv("CALCRF_ENV") or os.path.join(
        os.path.dirname(os.path.abspath(__file__)), ".env")
    CarregarEnv(caminhoEnv)

    if args.diag:
        Diagnostico(args.data.strftime("%Y-%m-%d"))
        return
    if not args.parquet:
        parser.error("informe o caminho do .parquet (ou use --diag).")

    Executar(args.parquet, args.data, colQtde=args.qtde,
             caminhoSaida=args.saida, usarBb=not args.sem_bb)


if __name__ == "__main__":
    main()
