# Automated Portfolio Manager 2.0

*[Versión en español](README.md)*

An **Excel + Power Query + VBA** tool that rebalances the investment portfolios of every client of an Argentine broker-dealer (ALyC). It takes the holdings export from the back office, compares each portfolio with the model assigned to the client, and returns, asset by asset, how much to buy or sell to get back to the model.

I use it in production to manage more than 300 client accounts. This repository shows how the tool works, with screenshots from a **demo version with 100% fictitious data**. The full code and the Excel workbook are not public; I can walk through them in an interview.

![Data flow](docs/flujo.svg)

## The problem it solves

With hundreds of portfolios and markets moving every day, checking by hand which client drifted from their profile takes hours and is error-prone. The APM reduces the process to three steps: paste the export, click **Refresh all**, and work through the order list.

## How it works

**Inputs** (workbook sheets):

| Sheet | Content |
| --- | --- |
| ORIGEN | Holdings export from the back office (account, security, quantity, market value) |
| CLIENTES | Client profile: model, risk profile, horizon, currency, goal |
| MODELOS | Model portfolios: target % per benchmark (ARS levels 1–3, USD levels 1–3, income, liquidity) |
| MAPEO_ACTIVOS | Security → benchmark (sub-market) dictionary |
| EXCEPCIONES | Client-specific rules: ring-fenced amounts and custom target % |
| ACTIVOS | Market ticker list |

**Level 1: by benchmark (`CARTERAS` query).** Groups holdings by client and benchmark, brings in the model's target % (or the client's exception), deducts ring-fenced amounts and computes:

```
adjusted_total  = portfolio_total − ring_fenced_amount
target_amount   = adjusted_total × target_pct
adjustment      = target_amount − actual_amount
Alert           = OK if |adjustment| ≤ tolerance × adjusted_total; otherwise BUY / SELL
                  (excess cash is flagged DISTRIBUTE: cash is not sold, it is invested)
```

**Level 2: by asset (`SALIDA OPERAR ACTIVOS` query).** Each benchmark's adjustment is split across the assets the client already holds, in proportion to their weight within the benchmark. The ticker is extracted from the security description, and `suma_pct_objetivo` flags clients whose held benchmarks add up to less than 100% of the model (a benchmark still to be bought).

**Dashboards.** Pivot tables with slicers by account, model, benchmark and action: orders to execute, buy/sell summary per client, a single client's portfolio, and holders of a given security.

## Screenshots (fictitious data)

**Orders by asset** (SALIDA OPERAR ACTIVOS), with the benchmark alert and the per-asset action:

![Orders by asset](docs/capturas/salida-operar-activos.png)

**Orders dashboard** and per-client summary with slicers:

![Orders dashboard](docs/capturas/tablero-ordenes.png)

![Summary and slicers](docs/capturas/tablero-resumen-segmentaciones.png)

## Included tools

- **Matrix-suggested model:** proposes a model from risk profile, horizon, amount and currency (XLOOKUP over a risk matrix).
- **Exceptions with a control:** client-specific targets; the tool warns when they don't offset each other (don't add up to 100%).
- **Review traffic light:** exceptions are colour-coded by review date (overdue, next 7 days, next 30).
- **Model sheets with a calculator:** suggested tickers per sub-market and amounts to build a new portfolio.
- **Configurable tolerance:** `TOLERANCIA` cell on the MODELOS sheet (2% by default).
- **VBA macros:** `ActualizarTodo` (queries and pivots in the right order), `ExportarOrdenes` (workbook with the day's orders and estimated nominal quantities) and `ValidarDatos` (unmapped securities, clients without a profile or model, unbalanced exceptions).

## Code samples

- [`fragmentos/alerta_rebalanceo.pq`](fragmentos/alerta_rebalanceo.pq): target, adjustment and alert per benchmark (Power Query / M).
- [`fragmentos/reparto_por_activo.pq`](fragmentos/reparto_por_activo.pq): splitting the adjustment across assets (Power Query / M).
- [`fragmentos/ActualizarTodo.bas`](fragmentos/ActualizarTodo.bas): ordered refresh of queries and pivot tables (VBA).

The full logic is also implemented in Python to cross-check the workbook's results.

## Stack

Excel 365 · Power Query (M language) · VBA · Pivot tables and slicers · Python (verification)

## Author

Marcos — portfolio manager and developer of financial tools.

© 2026 Marcos. All rights reserved (see [LICENSE](LICENSE)).
