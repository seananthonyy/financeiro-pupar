# financeiro-pupar

Script **avulso e self-contained** para pegar o **PUPar** de vários tickers numa data
(a partir de um `.parquet` de estoque) e montar o **financeiro** (`PUPar × quantidade`).

Um arquivo só (`financeiro_pupar.py`), sem dependência de repositório — só precisa de
`pandas` + `pyarrow`. O cliente de API (FI Analytics → B3 → bondbuilder) está embutido.

## Como funciona

1. Lê o `.parquet` achando as colunas **`Ticker`** e **`Data Estoque`**.
2. Filtra as linhas cujo `Data Estoque` == data de execução (**hoje**, por padrão).
3. Para cada ticker, busca o **PUPar** na data: **FI Analytics primeiro, depois B3**
   (e o bondbuilder da FI como último fallback). Em cada fonte **chuta a escala do PU**
   `1000 → 100 → 1` e usa a primeira chamada que responder — o PUPar é intrínseco ao
   papel na data e não depende do PU informado; o chute só evita erro por escala.
4. Se houver coluna de quantidade/estoque, calcula **`Financeiro = PUPar × qtde`**.
5. Grava `.xlsx` (ou `.csv`) e imprime um resumo.

## Rodar

```bash
pip install pandas pyarrow openpyxl        # se ainda não tiver
python financeiro_pupar.py CAMINHO.parquet
```

Opções:

| flag | o que faz |
|---|---|
| `--data AAAA-MM-DD` | data do estoque/PUPar (padrão: hoje) |
| `--qtde COLUNA` | coluna de quantidade p/ o financeiro (auto-detecta se omitir) |
| `--saida CAMINHO` | saída `.xlsx` ou `.csv` (padrão: ao lado do parquet) |
| `--sem-bb` | não usa o fallback bondbuilder |
| `--env CAMINHO.env` | `.env` com as credenciais (fallback ao ambiente) |
| `--diag` | só imprime diagnóstico de proxy/credenciais e sai |

## Credenciais e proxy (banco)

Lidos de **variáveis de ambiente**, com fallback num `.env` (`CHAVE=valor`):

| variável de ambiente | chave equivalente no `.env` | uso |
|---|---|---|
| `token_calc_b3` | `B3_CALC_TOKEN` | token da B3 Calculator |
| `token_fianalytics` | `FIANALYTICS_API_KEY` | chave da FI Analytics |
| `user_fianalytics` | `FIANALYTICS_USER` | e-mail p/ o bondbuilder |
| `proxy_https` / `proxy_http` | — | proxy `http://USUARIO:SENHA@HOST:PORTA` |

Sem as variáveis de proxy → conexão direta. O `.env` é procurado em `--env`, depois na
env var `CALCRF_ENV`, depois num `.env` ao lado do script. Confira tudo com `--diag`.
