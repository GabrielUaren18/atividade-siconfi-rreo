# Atividade: Extração e Manipulação de Dados do Siconfi

**Instituto Federal do Ceará - Campus Boa Viagem**
**Disciplina:** Ciência de Dados - Professor Magno Prudencio
**Equipe:** Gabriel Uaren e Halef Alves de Morais (@221halef)

Coleta, tratamento e consolidação dos dados do **RREO** (Relatório Resumido da
Execução Orçamentária) a partir da API do **Siconfi / Tesouro Nacional**.

## Conteúdo

| Arquivo | Descrição |
|---|---|
| `coleta_rreo.py` | Código completo e parametrizável da coleta |
| `respostas_secao2.md` | Respostas das questões 6 a 8 com os resultados reais |
| `resumo_uf.xlsx` | Resumo da coleta das UFs |
| `resumo_municipios_ce.xlsx` | Resumo da coleta dos municípios do Ceará |

Os conjuntos de dados completos estão na seção **Releases** deste
repositório (arquivo `entrega_atividade.zip`), porque passam do limite de
100 MB por arquivo do GitHub:

- `rreo_ufs.xlsx` - dados consolidados das 27 UFs (2020-2026)
- `dados_municipios_ce/rreo_2020..2026.csv` - dados dos 184 municípios do
  Ceará (2020-2026)

> **Por que no GitHub?** O arquivo com os dados completos é muito pesado e
> não foi aceito pelo Google Classroom, que possui limite de tamanho por
> envio. Por isso, a entrega foi publicada neste repositório do GitHub
> (código, respostas e resumos no repositório; dados completos na Release
> `v1.0`).

## Resultados

- **UFs:** 1.134 combinações, 3.847.206 registros, maior volume no Ceará
  (2025, 6º bimestre) com 5.201 registros.
- **Municípios do Ceará:** 7.728 combinações, 10.770.378 registros, maior
  volume em Fortaleza (2023, 6º bimestre) com 3.686 registros.
- Total: **14.617.584 registros**, sem erros após retentativa dos HTTP 429.

## Como executar

```bash
pip install requests pandas openpyxl xlsxwriter

# Consulta 1 - Unidades da Federação
python coleta_rreo.py --consulta ufs --entes ufs --anos 2020-2026 \
    --periodos 1-6 --consolidado rreo_ufs.xlsx --resumo resumo_uf.xlsx

# Consulta 2 - Municípios do Ceará
python coleta_rreo.py --consulta municipios_ce --entes municipios-ce \
    --anos 2020-2026 --periodos 1-6 \
    --consolidado rreo_municipios_ce.xlsx \
    --resumo resumo_municipios_ce.xlsx
```

## API

- URL base: `https://apidatalake.tesouro.gov.br/ords/siconfi/tt`
- Endpoint do RREO: `/rreo`
- Parâmetros: `an_exercicio`, `nr_periodo` (1 a 6, bimestral),
  `co_tipo_demonstrativo`, `id_ente` (código IBGE), `limit`/`offset`
