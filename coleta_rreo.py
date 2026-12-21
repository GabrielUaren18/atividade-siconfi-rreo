#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
coleta_rreo.py
==============

Coleta parametrizavel de dados do RREO (Relatorio Resumido da Execucao
Orcamentaria) na API do Siconfi / Tesouro Nacional.

O script foi escrito para a atividade da disciplina Ciencia de Dados
(IFCE - Campus Boa Viagem) e atende as duas consultas pedidas:

  * Consulta 1 - todas as Unidades da Federacao (26 estados + DF), 2020-2026
  * Consulta 2 - todos os municipios do Ceara (184), 2020-2026

Para cada combinacao (ente x ano x periodo) o script:

  1. consulta a API com paginacao (limit/offset/hasMore);
  2. tenta novamente em caso de erro de rede ou HTTP 429/5xx;
  3. grava os registros brutos em um arquivo .csv.gz proprio;
  4. registra o resultado (quantidade, requisicoes, situacao) em
     progresso.jsonl, o que permite interromper e continuar a coleta;
  5. ao final, consolida tudo em um unico .xlsx (uma aba por ano,
     dividindo em partes quando passa do limite de linhas do Excel)
     e monta o arquivo de resumo da coleta.

Exemplos de uso
---------------

  # teste rapido (2 municipios, 1 ano, 2 periodos, sem gerar xlsx)
  py coleta_rreo.py --consulta teste --entes 2300101,2300150 \
      --anos 2024 --periodos 1-2 --sem-xlsx

  # Consulta 1 - Unidades da Federacao
  py coleta_rreo.py --consulta ufs --entes ufs --anos 2020-2026 \
      --periodos 1-6 --consolidado rreo_ufs.xlsx --resumo resumo_uf.xlsx

  # Consulta 2 - Municipios do Ceara
  py coleta_rreo.py --consulta municipios_ce --entes municipios-ce \
      --anos 2020-2026 --periodos 1-6 \
      --consolidado rreo_municipios_ce.xlsx \
      --resumo resumo_municipios_ce.xlsx

Parametros principais
---------------------

  --entes      ufs | municipios-ce | todos | lista de codigos IBGE
  --anos       ex.: 2020-2026 ou 2024
  --periodos   ex.: 1-6 (RREO e bimestral, portanto 1 a 6)
  --tipo       co_tipo_demonstrativo (padrao: RREO)
  --anexos     filtro local opcional, ex.: "RREO-Anexo 01,RREO-Anexo 02"
               (a API nao possui filtro por anexo: ela devolve todos)
  --workers    requisicoes simultaneas (padrao: 6)
  --refazer    ignora a coleta anterior e baixa tudo de novo

Requisitos: requests, pandas, openpyxl e xlsxwriter.
"""

from __future__ import annotations

import argparse
import gzip
import json
import math
import os
import random
import sys
import threading
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime

import pandas as pd
import requests

# ---------------------------------------------------------------------------
# Configuracoes gerais
# ---------------------------------------------------------------------------

URL_BASE_PADRAO = "https://apidatalake.tesouro.gov.br/ords/siconfi/tt"

# a API devolve no maximo 5000 registros por pagina
LIMITE_PAGINA = 5000

# limite de linhas por aba do Excel (com uma margem de seguranca)
MAX_LINHAS_ABA = 1_000_000

TIMEOUT = 120

STATUS_REPETIR = {429, 500, 502, 503, 504}

DIR_SCRIPT = os.path.dirname(os.path.abspath(__file__))


# ---------------------------------------------------------------------------
# Utilidades
# ---------------------------------------------------------------------------

def log(msg: str) -> None:
    """Imprime mensagem com horario (sem quebrar em consoles cp1252)."""
    try:
        print(f"[{datetime.now():%H:%M:%S}] {msg}", flush=True)
    except UnicodeEncodeError:
        print(msg.encode("ascii", "replace").decode("ascii"), flush=True)


def parse_intervalo(texto: str) -> list[int]:
    """'1-6' -> [1,2,3,4,5,6]; '2024' -> [2024]; '1,3,5' -> [1,3,5]."""
    valores: list[int] = []
    for parte in str(texto).split(","):
        parte = parte.strip()
        if not parte:
            continue
        if "-" in parte:
            inicio, fim = parte.split("-", 1)
            valores.extend(range(int(inicio), int(fim) + 1))
        else:
            valores.append(int(parte))
    return sorted(set(valores))


def ler_jsonl(caminho: str) -> dict[tuple, dict]:
    """Le o log de progresso e devolve {chave: registro} (ultimo vale)."""
    registros: dict[tuple, dict] = {}
    if not os.path.exists(caminho):
        return registros
    with open(caminho, "r", encoding="utf-8") as fh:
        for linha in fh:
            linha = linha.strip()
            if not linha:
                continue
            try:
                item = json.loads(linha)
            except json.JSONDecodeError:
                continue
            chave = (item["cod_ibge"], item["ano"], item["periodo"], item["tipo"])
            registros[chave] = item
    return registros


# ---------------------------------------------------------------------------
# Entes
# ---------------------------------------------------------------------------

def listar_entes(sessao: requests.Session, url_base: str,
                 diretorio: str) -> pd.DataFrame:
    """Baixa a lista de entes do Siconfi (com cache em disco)."""
    cache = os.path.join(diretorio, "entes.json")
    if os.path.exists(cache):
        with open(cache, "r", encoding="utf-8") as fh:
            return pd.DataFrame(json.load(fh))

    log("Baixando lista de entes do Siconfi...")
    itens: list[dict] = []
    offset = 0
    while True:
        params = {"limit": LIMITE_PAGINA, "offset": offset}
        resposta = sessao.get(f"{url_base}/entes", params=params, timeout=TIMEOUT)
        resposta.raise_for_status()
        dados = resposta.json()
        itens.extend(dados.get("items", []))
        if not dados.get("hasMore"):
            break
        offset += dados.get("limit", LIMITE_PAGINA)

    os.makedirs(diretorio, exist_ok=True)
    with open(cache, "w", encoding="utf-8") as fh:
        json.dump(itens, fh, ensure_ascii=False)

    df = pd.DataFrame(itens)
    df["uf"] = df["uf"].fillna("").str.strip()
    df["esfera"] = df["esfera"].fillna("").str.strip()
    log(f"Lista de entes carregada: {len(df)} entes.")
    return df


def selecionar_entes(df_entes: pd.DataFrame, selecao: str) -> pd.DataFrame:
    """Resolve --entes em uma tabela com (cod_ibge, ente, esfera, uf)."""
    if selecao in ("ufs", "uf"):
        # 26 estados + DF (esferas E/D); exclui a Uniao (codigo 1)
        df = df_entes[(df_entes["cod_ibge"].astype(int) < 100)
                      & (df_entes["cod_ibge"].astype(int) != 1)]
        df = df[df["esfera"].isin(["E", "D"])]
        df = df.drop_duplicates(subset="cod_ibge")
        df = df.sort_values("cod_ibge")
        return df[["cod_ibge", "ente", "esfera", "uf"]].reset_index(drop=True)

    if selecao in ("municipios-ce", "municipios_ce", "municipios"):
        df = df_entes[(df_entes["uf"] == "CE") & (df_entes["esfera"] == "M")]
        df = df.drop_duplicates(subset="cod_ibge").sort_values("cod_ibge")
        return df[["cod_ibge", "ente", "esfera", "uf"]].reset_index(drop=True)

    if selecao in ("todos", "all"):
        df = df_entes.drop_duplicates(subset="cod_ibge").sort_values("cod_ibge")
        return df[["cod_ibge", "ente", "esfera", "uf"]].reset_index(drop=True)

    # lista explicita de codigos IBGE
    codigos = [int(c) for c in selecao.split(",") if c.strip()]
    df = df_entes[df_entes["cod_ibge"].astype(int).isin(codigos)]
    df = df.drop_duplicates(subset="cod_ibge").sort_values("cod_ibge")
    if len(df) < len(codigos):
        # codigo que nao esta na lista de entes: mantem mesmo assim
        conhecidos = set(df["cod_ibge"].astype(int))
        extras = pd.DataFrame([
            {"cod_ibge": c, "ente": f"Ente {c}", "esfera": "", "uf": ""}
            for c in codigos if c not in conhecidos
        ])
        df = pd.concat([df[["cod_ibge", "ente", "esfera", "uf"]], extras])
    return df[["cod_ibge", "ente", "esfera", "uf"]].reset_index(drop=True)


# ---------------------------------------------------------------------------
# Coleta
# ---------------------------------------------------------------------------

_thread_local = threading.local()


def sessao_do_thread() -> requests.Session:
    """Uma Session por thread (requests nao garante uso concorrente)."""
    if not hasattr(_thread_local, "sessao"):
        _thread_local.sessao = requests.Session()
    return _thread_local.sessao


def coletar_periodo(url_base: str, id_ente: int, ano: int, periodo: int,
                    tipo: str, anexos: set[str] | None,
                    max_tentativas: int = 4) -> tuple[list[dict], int, str, str]:
    """Coleta um ente/ano/periodo.

    Retorna (registros, n_requisicoes, situacao, mensagem_erro), onde
    situacao e 'sucesso', 'resposta vazia' ou 'erro'.
    """
    sessao = sessao_do_thread()
    params = {
        "an_exercicio": ano,
        "nr_periodo": periodo,
        "co_tipo_demonstrativo": tipo,
        "id_ente": int(id_ente),
        "limit": LIMITE_PAGINA,
        "offset": 0,
    }
    registros: list[dict] = []
    requisicoes = 0
    erro = ""

    while True:
        dados = None
        for tentativa in range(1, max_tentativas + 1):
            requisicoes += 1
            try:
                resposta = sessao.get(f"{url_base}/rreo", params=params,
                                      timeout=TIMEOUT)
                if resposta.status_code == 200:
                    dados = resposta.json()
                    break
                erro = f"HTTP {resposta.status_code}"
                if resposta.status_code not in STATUS_REPETIR:
                    break
            except requests.RequestException as exc:
                erro = f"{type(exc).__name__}: {exc}"
            if tentativa < max_tentativas:
                time.sleep(min(30, 2 ** tentativa + random.random()))

        if dados is None:
            return registros, requisicoes, "erro", erro

        itens = dados.get("items", [])
        if anexos:
            itens = [r for r in itens if r.get("anexo") in anexos]
        registros.extend(itens)

        if not dados.get("hasMore"):
            break
        params["offset"] += dados.get("limit", LIMITE_PAGINA)

    if registros:
        return registros, requisicoes, "sucesso", ""
    return registros, requisicoes, "resposta vazia", ""


# ---------------------------------------------------------------------------
# Consolidacao
# ---------------------------------------------------------------------------

def consolidar_xlsx(diretorio_dados: str, progresso: dict[tuple, dict],
                    saida: str, max_linhas: int = MAX_LINHAS_ABA) -> dict:
    """Escreve todos os registros em um unico xlsx (abas por ano)."""
    import xlsxwriter

    os.makedirs(os.path.dirname(os.path.abspath(saida)), exist_ok=True)
    pasta_bruta = os.path.join(diretorio_dados, "brutos")

    arquivos: list[tuple[int, int, int, str]] = []
    for item in progresso.values():
        if item["situacao"] != "sucesso":
            continue
        caminho = os.path.join(pasta_bruta, item["arquivo"])
        if os.path.exists(caminho):
            arquivos.append((item["ano"], item["cod_ibge"], item["periodo"],
                             caminho))
    arquivos.sort()

    log(f"Consolidando {len(arquivos)} arquivos em {saida} ...")
    workbook = xlsxwriter.Workbook(saida, {"constant_memory": True,
                                           "strings_to_numbers": False,
                                           "strings_to_urls": False})
    formato_cabecalho = workbook.add_format({"bold": True})

    cabecalho: list[str] | None = None
    planilha = None
    linha = 0
    aba_atual = ""
    aba_partes: dict[str, int] = {}
    total_linhas = 0

    def nova_aba(nome_base: str):
        nonlocal planilha, linha, aba_atual
        parte = aba_partes.get(nome_base, 0) + 1
        aba_partes[nome_base] = parte
        nome = nome_base if parte == 1 else f"{nome_base}_p{parte}"
        planilha = workbook.add_worksheet(nome[:31])
        linha = 0
        aba_atual = nome
        planilha.write_row(0, 0, cabecalho, formato_cabecalho)
        linha = 1

    ano_corrente = None
    for ano, _cod, _periodo, caminho in arquivos:
        try:
            df = pd.read_csv(caminho, compression="gzip")
        except Exception as exc:  # arquivo corrompido: nao interrompe
            log(f"AVISO: falha ao ler {caminho}: {exc}")
            continue
        if df.empty:
            continue
        if cabecalho is None:
            cabecalho = list(df.columns)
        df = df.reindex(columns=cabecalho)

        ano_base = str(ano)
        if ano_corrente != ano or planilha is None:
            ano_corrente = ano
            nova_aba(ano_base)

        for registro in df.itertuples(index=False, name=None):
            if linha >= max_linhas:
                nova_aba(ano_base)
            valores = [None if (isinstance(v, float) and math.isnan(v)) else v
                       for v in registro]
            planilha.write_row(linha, 0, valores)
            linha += 1
            total_linhas += 1

    workbook.close()
    log(f"Arquivo consolidado gerado: {saida} ({total_linhas} linhas de dados)")
    return {"saida": saida, "linhas": total_linhas, "abas": sum(aba_partes.values())}


def consolidar_csv(diretorio_dados: str, progresso: dict[tuple, dict],
                   saida_dir: str) -> list[str]:
    """Consolida os registros em um CSV por ano (rapido, sem Excel).

    Separador ';' e decimal ',' para abrir direto no Excel em portugues.
    """
    pasta_bruta = os.path.join(diretorio_dados, "brutos")
    os.makedirs(saida_dir, exist_ok=True)
    por_ano: dict[int, list[tuple[int, int, str]]] = {}
    for item in progresso.values():
        if item["situacao"] != "sucesso":
            continue
        caminho = os.path.join(pasta_bruta, item["arquivo"])
        if os.path.exists(caminho):
            por_ano.setdefault(item["ano"], []).append(
                (item["cod_ibge"], item["periodo"], caminho))

    saidas = []
    for ano in sorted(por_ano):
        destino = os.path.join(saida_dir, f"rreo_{ano}.csv")
        partes = sorted(por_ano[ano])
        with open(destino, "w", encoding="utf-8-sig", newline="") as fh:
            primeiro = True
            for _cod, _periodo, caminho in partes:
                df = pd.read_csv(caminho, compression="gzip")
                df.to_csv(fh, sep=";", decimal=",", index=False,
                          header=primeiro, lineterminator="\n")
                primeiro = False
        saidas.append(destino)
        log(f"CSV consolidado gerado: {destino}")
    return saidas


def montar_resumo(progresso: dict[tuple, dict], entes: pd.DataFrame) -> pd.DataFrame:
    """Resumo da coleta (uma linha por combinacao de parametros)."""
    nomes = {int(r.cod_ibge): r.ente for r in entes.itertuples()}
    linhas = []
    for chave in sorted(progresso):
        item = progresso[chave]
        linhas.append({
            "ente": nomes.get(int(item["cod_ibge"]), item.get("ente", "")),
            "cod_ibge": item["cod_ibge"],
            "ano": item["ano"],
            "periodicidade": item.get("periodicidade", "B"),
            "periodo": item["periodo"],
            "tipo_demonstrativo": item["tipo"],
            "qtd_registros": item["qtd_registros"],
            "qtd_requisicoes": item["requisicoes"],
            "situacao": item["situacao"],
            "erro": item.get("erro", ""),
        })
    df = pd.DataFrame(linhas)
    ordem = {"sucesso": 0, "resposta vazia": 1, "erro": 2}
    df["_ordem"] = df["situacao"].map(ordem)
    df = df.sort_values(["ano", "cod_ibge", "periodo", "_ordem"])
    return df.drop(columns="_ordem").reset_index(drop=True)


def salvar_resumo(df_resumo: pd.DataFrame, saida: str) -> None:
    os.makedirs(os.path.dirname(os.path.abspath(saida)), exist_ok=True)
    with pd.ExcelWriter(saida, engine="openpyxl") as writer:
        df_resumo.to_excel(writer, sheet_name="resumo", index=False)
    log(f"Resumo da coleta gerado: {saida} ({len(df_resumo)} combinacoes)")


def gerar_relatorio(df_resumo: pd.DataFrame, saida: str) -> dict:
    """Responde as perguntas 6, 7 e 8 da atividade com os dados coletados."""
    if df_resumo.empty:
        return {}
    sucesso = df_resumo[df_resumo["situacao"] == "sucesso"]
    relatorio = {
        "q6_requisicoes": int(df_resumo["qtd_requisicoes"].sum()),
        "q6_requisicoes_por_situacao": {
            k: int(v) for k, v in df_resumo.groupby("situacao")["qtd_requisicoes"].sum().items()
        },
        "q8_total_registros": int(df_resumo["qtd_registros"].sum()),
        "qtd_combinacoes": int(len(df_resumo)),
        "qtd_combinacoes_por_situacao": {
            k: int(v) for k, v in df_resumo["situacao"].value_counts().items()
        },
    }
    if not sucesso.empty:
        idx = sucesso["qtd_registros"].idxmax()
        maior = sucesso.loc[idx]
        relatorio["q7_maior_combinacao"] = {
            "ente": str(maior["ente"]),
            "cod_ibge": int(maior["cod_ibge"]),
            "ano": int(maior["ano"]),
            "periodicidade": str(maior["periodicidade"]),
            "periodo": int(maior["periodo"]),
            "tipo_demonstrativo": str(maior["tipo_demonstrativo"]),
            "qtd_registros": int(maior["qtd_registros"]),
        }
    with open(saida, "w", encoding="utf-8") as fh:
        json.dump(relatorio, fh, ensure_ascii=False, indent=2)
    log(f"Relatorio gerado: {saida}")
    return relatorio


# ---------------------------------------------------------------------------
# Programa principal
# ---------------------------------------------------------------------------

def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description="Coleta parametrizavel do RREO na API do Siconfi.")
    parser.add_argument("--consulta", default="consulta",
                        help="nome da consulta (define as pastas/arquivos)")
    parser.add_argument("--entes", default="ufs",
                        help="ufs | municipios-ce | todos | lista de codigos IBGE")
    parser.add_argument("--anos", default="2020-2026",
                        help="ex.: 2020-2026 ou 2024")
    parser.add_argument("--periodos", default="1-6",
                        help="periodos bimestrais do RREO (ex.: 1-6)")
    parser.add_argument("--tipo", default="RREO",
                        help="co_tipo_demonstrativo (padrao: RREO)")
    parser.add_argument("--anexos", default="",
                        help="filtro local opcional de anexos, separados por virgula")
    parser.add_argument("--url-base", default=URL_BASE_PADRAO)
    parser.add_argument("--saida-dir", default=DIR_SCRIPT,
                        help="pasta da atividade onde os arquivos serao salvos")
    parser.add_argument("--consolidado", default="",
                        help="nome do xlsx consolidado (ex.: rreo_ufs.xlsx)")
    parser.add_argument("--resumo", default="",
                        help="nome do xlsx de resumo (ex.: resumo_uf.xlsx)")
    parser.add_argument("--workers", type=int, default=6)
    parser.add_argument("--max-tentativas", type=int, default=4)
    parser.add_argument("--limite-entes", type=int, default=0,
                        help="processa apenas os N primeiros entes (teste)")
    parser.add_argument("--refazer", action="store_true",
                        help="ignora a coleta anterior")
    parser.add_argument("--sem-xlsx", action="store_true",
                        help="nao gera o xlsx consolidado (apenas coleta)")
    parser.add_argument("--tambem-csv", action="store_true",
                        help="gera tambem um CSV consolidado por ano (rapido)")
    args = parser.parse_args(argv)

    anos = parse_intervalo(args.anos)
    periodos = parse_intervalo(args.periodos)
    anexos = {a.strip() for a in args.anexos.split(",") if a.strip()}

    diretorio_dados = os.path.join(args.saida_dir, "dados", args.consulta)
    pasta_bruta = os.path.join(diretorio_dados, "brutos")
    os.makedirs(pasta_bruta, exist_ok=True)
    caminho_progresso = os.path.join(diretorio_dados, "progresso.jsonl")

    if args.refazer and os.path.exists(caminho_progresso):
        os.replace(caminho_progresso,
                   caminho_progresso + f".bak_{datetime.now():%Y%m%d_%H%M%S}")

    sessao = requests.Session()
    entes = listar_entes(sessao, args.url_base, diretorio_dados)
    entes = selecionar_entes(entes, args.entes)
    if args.limite_entes:
        entes = entes.head(args.limite_entes)
    entes.to_csv(os.path.join(diretorio_dados, "entes.csv"),
                 index=False, encoding="utf-8-sig")
    log(f"Consulta '{args.consulta}': {len(entes)} entes, "
        f"anos {anos[0]}..{anos[-1]}, periodos {periodos[0]}..{periodos[-1]}, "
        f"tipo {args.tipo}.")

    progresso = {} if args.refazer else ler_jsonl(caminho_progresso)
    if progresso:
        log(f"Progresso anterior encontrado: {len(progresso)} combinacoes.")

    combinacoes = []
    for ente in entes.itertuples():
        for ano in anos:
            for periodo in periodos:
                chave = (int(ente.cod_ibge), ano, periodo, args.tipo)
                if chave in progresso:
                    continue
                combinacoes.append((int(ente.cod_ibge), str(ente.ente),
                                    ano, periodo))
    log(f"Combinacoes a coletar: {len(combinacoes)} "
        f"({args.workers} requisicoes simultaneas).")

    trava = threading.Lock()
    concluidas = 0

    def fechar_registro(id_ente: int, nome: str, ano: int, periodo: int,
                        registros: list[dict], requisicoes: int,
                        situacao: str, erro: str) -> None:
        nome_arquivo = f"{id_ente}_{ano}_{periodo}.csv.gz"
        if registros:
            df = pd.DataFrame(registros)
            df.to_csv(os.path.join(pasta_bruta, nome_arquivo),
                      index=False, compression="gzip", encoding="utf-8-sig")
        registro = {
            "cod_ibge": id_ente,
            "ente": nome,
            "ano": ano,
            "periodicidade": "B",
            "periodo": periodo,
            "tipo": args.tipo,
            "anexos_filtrados": sorted(anexos),
            "qtd_registros": len(registros),
            "requisicoes": requisicoes,
            "situacao": situacao,
            "erro": erro,
            "arquivo": nome_arquivo if registros else "",
            "coletado_em": datetime.now().isoformat(timespec="seconds"),
        }
        with trava:
            progresso[(id_ente, ano, periodo, args.tipo)] = registro
            with open(caminho_progresso, "a", encoding="utf-8") as fh:
                fh.write(json.dumps(registro, ensure_ascii=False) + "\n")
            nonlocal concluidas
            concluidas += 1
            if concluidas % 100 == 0 or concluidas == len(combinacoes):
                log(f"  {concluidas}/{len(combinacoes)} combinacoes concluidas")

    inicio = time.time()
    with ThreadPoolExecutor(max_workers=max(1, args.workers)) as executor:
        futuros = {
            executor.submit(coletar_periodo, args.url_base, id_ente, ano,
                            periodo, args.tipo, anexos, args.max_tentativas): (
                id_ente, nome, ano, periodo)
            for id_ente, nome, ano, periodo in combinacoes
        }
        for futuro in as_completed(futuros):
            id_ente, nome, ano, periodo = futuros[futuro]
            try:
                registros, requisicoes, situacao, erro = futuro.result()
            except Exception as exc:  # nao interrompe a coleta inteira
                registros, requisicoes, situacao, erro = [], 0, "erro", str(exc)
            fechar_registro(id_ente, nome, ano, periodo, registros,
                            requisicoes, situacao, erro)

    duracao = time.time() - inicio
    log(f"Coleta concluida em {duracao / 60:.1f} min.")

    df_resumo = montar_resumo(progresso, entes)
    nome_resumo = args.resumo or f"resumo_{args.consulta}.xlsx"
    salvar_resumo(df_resumo, os.path.join(args.saida_dir, nome_resumo))
    if args.tambem_csv:
        consolidar_csv(diretorio_dados, progresso,
                       os.path.join(diretorio_dados, "csv"))
    if not args.sem_xlsx:
        nome_consolidado = args.consolidado or f"rreo_{args.consulta}.xlsx"
        consolidar_xlsx(diretorio_dados, progresso,
                        os.path.join(args.saida_dir, nome_consolidado))

    relatorio = gerar_relatorio(
        df_resumo, os.path.join(diretorio_dados, "relatorio.json"))
    if relatorio:
        log("Resumo geral:")
        log(f"  requisicoes: {relatorio['q6_requisicoes']}")
        log(f"  registros:   {relatorio['q8_total_registros']}")
        log(f"  combinacoes: {relatorio['qtd_combinacoes']} "
            f"{relatorio['qtd_combinacoes_por_situacao']}")
        if "q7_maior_combinacao" in relatorio:
            maior = relatorio["q7_maior_combinacao"]
            log(f"  maior: {maior['ente']} ({maior['cod_ibge']}) "
                f"{maior['ano']} periodo {maior['periodo']}: "
                f"{maior['qtd_registros']} registros")
    return 0


if __name__ == "__main__":
    sys.exit(main())
