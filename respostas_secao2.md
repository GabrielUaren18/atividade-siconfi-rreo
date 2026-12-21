# Atividade Siconfi/RREO - Respostas da seção 2

**Disciplina:** Ciência de Dados - IFCE Campus Boa Viagem
**Coleta:** `coleta_rreo.py` (código completo entregue junto)
**API:** `https://apidatalake.tesouro.gov.br/ords/siconfi/tt/rreo`

## Metodologia resumida

- **Parâmetros usados:** `an_exercicio` (2020 a 2026), `nr_periodo` (1 a 6,
  pois o RREO é bimestral), `co_tipo_demonstrativo = "RREO"` e `id_ente`
  (código IBGE do ente: 2 dígitos para UF/DF e 7 para município).
- **Paginação:** `limit=5000` / `offset` até `hasMore = false`.
- **Anexos:** a API não aceita filtro por anexo; cada consulta já retorna
  todos os anexos do ente/período. O código aceita um filtro local opcional
  (`--anexos`).
- **Entes:** 27 UFs (26 estados + DF) e os 184 municípios do Ceará,
  obtidos do endpoint `/entes` do próprio Siconfi.
- **Integridade:** todas as respostas HTTP 429 (limite do servidor) foram
  retentadas até a coleta fechar **sem erros**. Cada combinação também foi
  salva individualmente (`dados/<consulta>/brutos/*.csv.gz` e
  `progresso.jsonl`), permitindo retomar a coleta sem perda.

---

## 6. Quantas requisições foram realizadas à API em cada consulta?

| Consulta | Combinações (ente × ano × período) | Requisições HTTP da coleta final | Retentativas por HTTP 429 | **Total de requisições HTTP** |
|---|---|---|---|---|
| UFs | 1.134 | 1.191 | 64 | **1.255** |
| Municípios do CE | 7.728 | 8.442 | 3.168 | **11.610** |

Observações:

- O "total" inclui as tentativas que receberam HTTP 429 e foram repetidas.
- O retorno de cada consulta pode exigir mais de uma requisição por causa da
  paginação (limite de 5.000 registros por página); em geral 1 página por
  combinação, 2 quando o ente tem muitos registros.
- As requisições ao endpoint `/entes` (lista de entes) não estão contadas.

## 7. Qual combinação de parâmetros retornou o maior número de registros em cada consulta?

| Consulta | Ente | Código IBGE | Ano | Periocidade | Período | Registros |
|---|---|---|---|---|---|---|
| UFs | Ceará (Governo do Estado) | 23 | 2025 | B (bimestral) | 6 | **5.201** |
| Municípios do CE | Fortaleza | 2304400 | 2023 | B (bimestral) | 6 | **3.686** |

Os períodos 6 coincidem com o encerramento do exercício, quando o RREO do
6º bimestre consolida mais anexos/linhas.

## 8. Quantos registros foram coletados no total em cada consulta?

| Consulta | Registros coletados |
|---|---|
| UFs | **3.847.206** |
| Municípios do CE | **10.770.378** |

Situação das combinações após as retentativas:

| Consulta | Sucesso | Resposta vazia | Erro |
|---|---|---|---|
| UFs | 1.107 | 27 | 0 |
| Municípios do CE | 6.748 | 980 | 0 |

As "respostas vazias" ocorrem principalmente em períodos ainda não
publicados (por exemplo, bimestres de 2026) ou sem dados do ente; elas
constam nos arquivos de resumo exatamente para evidenciar a ausência de
dados, conforme pede o enunciado.

---

## Arquivos entregues

| Arquivo | Conteúdo |
|---|---|
| `coleta_rreo.py` | Código completo e parametrizável da coleta |
| `rreo_ufs.xlsx` | Dados consolidados das UFs (uma aba por ano) |
| `resumo_uf.xlsx` | Resumo por combinação: ente, IBGE, ano, periodicidade, período, tipo, registros, situação |
| `resumo_municipios_ce.xlsx` | Idem para os municípios |
| `dados/ufs/csv/rreo_2020..2026.csv` | CSV consolidado por ano (dados das UFs) |
| `dados/municipios_ce/csv/rreo_2020..2026.csv` | CSV consolidado por ano (municípios) |

Como os conjuntos passam de 1 milhão de linhas (limite de uma aba do Excel),
o `rreo_ufs.xlsx` usa **uma aba por ano**. O conjunto dos municípios é
entregue em **CSV por ano** (formato completo e mais leve); o `.xlsx`
equivalente pode ser gerado a qualquer momento com o comando abaixo, a partir
dos dados já salvos (sem baixar nada de novo):

```
py coleta_rreo.py --consulta municipios_ce --entes municipios-ce \
    --anos 2020-2026 --periodos 1-6 \
    --consolidado rreo_municipios_ce.xlsx --resumo resumo_municipios_ce.xlsx
```
