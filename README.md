# Automated Portfolio Manager 2.0

*[English version](README.en.md)*

Herramienta en **Excel + Power Query + VBA** que rebalancea las carteras de inversión de todos los clientes de un agente de liquidación y compensación (ALyC). Toma el export de tenencias del back-office, compara cada cartera contra el modelo asignado al cliente y devuelve, activo por activo, cuánto comprar o vender para volver al modelo.

Lo uso en producción para administrar más de 300 comitentes. Este repositorio muestra cómo funciona la herramienta, con capturas de una **versión de demostración con datos 100% ficticios**. El código completo y el libro de Excel no son públicos; puedo mostrarlos en una entrevista.

![Flujo de datos](docs/flujo.svg)

## Qué problema resuelve

Con cientos de carteras y un mercado que se mueve todos los días, revisar a mano qué cliente se desvió de su perfil lleva horas y es propenso a errores. El APM reduce el proceso a tres pasos: pegar el export, pulsar **Actualizar todo** y operar la lista de órdenes.

## Cómo funciona

**Entradas** (hojas del libro):

| Hoja | Contenido |
| --- | --- |
| ORIGEN | Export de tenencias del back-office (comitente, especie, cantidad, valuación) |
| CLIENTES | Ficha de cada cliente: modelo, perfil de riesgo, plazo, moneda, objetivo |
| MODELOS | Carteras modelo: % objetivo por benchmark (Pesos niveles 1 a 3, USD niveles 1 a 3, Renta, Rentista, Liquidez) |
| MAPEO_ACTIVOS | Diccionario especie → benchmark (submercado) |
| EXCEPCIONES | Reglas por cliente: montos segregados y % objetivo propios |
| ACTIVOS | Lista de tickers del mercado |

**Nivel 1: por benchmark (consulta `CARTERAS`).** Agrupa las tenencias por cliente y benchmark, trae el % objetivo del modelo (o de la excepción del cliente), descuenta los montos segregados y calcula:

```
total_ajustado  = total_cartera − monto_segregado
monto_objetivo  = total_ajustado × pct_objetivo
monto_ajuste    = monto_objetivo − monto_real
Alerta          = OK si |monto_ajuste| ≤ tolerancia × total_ajustado; si no COMPRAR / VENDER
                  (en LIQUIDEZ el exceso se marca DISTRIBUIR: la liquidez no se vende, se invierte)
```

**Nivel 2: por activo (consulta `SALIDA OPERAR ACTIVOS`).** El ajuste de cada benchmark se reparte entre los activos que el cliente ya tiene, en proporción a su peso dentro del benchmark. Se extrae el ticker de la descripción de la especie y se agrega `suma_pct_objetivo`: si da menos de 100%, al cliente le falta un benchmark del modelo que hoy no tiene.

**Tableros.** Tablas dinámicas con segmentaciones por comitente, modelo, benchmark y acción: órdenes a ejecutar, resumen de compras y ventas por cliente, cartera de un cliente y tenedores de una especie.

## Capturas (datos ficticios)

**Órdenes por activo** (SALIDA OPERAR ACTIVOS), con la alerta por benchmark y la acción por activo:

![Salida operar activos](docs/capturas/salida-operar-activos.png)

**Tablero de órdenes a ejecutar** y resumen por comitente con segmentaciones:

![Tablero de órdenes](docs/capturas/tablero-ordenes.png)

![Resumen y segmentaciones](docs/capturas/tablero-resumen-segmentaciones.png)

## Herramientas incluidas

- **Modelo sugerido por matriz:** propone el modelo según perfil, plazo, monto y moneda (XLOOKUP sobre una matriz de riesgo).
- **Excepciones con control:** % objetivo propios por cliente; el sistema avisa si no compensan (si no suman 100%).
- **Semáforo de revisión:** las excepciones se pintan según su fecha de revisión (vencida, próximos 7 días, próximos 30).
- **Fichas de modelo con calculadora:** tickers sugeridos por submercado y montos para armar una cartera nueva.
- **Tolerancia configurable:** celda `TOLERANCIA` en la hoja MODELOS (2% por defecto).
- **Macros VBA:** `ActualizarTodo` (consultas y dinámicas en el orden correcto), `ExportarOrdenes` (libro con las órdenes del día y nominales estimados) y `ValidarDatos` (especies sin mapeo, clientes sin ficha o sin modelo, excepciones sin compensar).

## Fragmentos de código

- [`fragmentos/alerta_rebalanceo.pq`](fragmentos/alerta_rebalanceo.pq): objetivo, ajuste y alerta por benchmark (Power Query / M).
- [`fragmentos/reparto_por_activo.pq`](fragmentos/reparto_por_activo.pq): reparto del ajuste entre activos (Power Query / M).
- [`fragmentos/ActualizarTodo.bas`](fragmentos/ActualizarTodo.bas): actualización ordenada de consultas y tablas dinámicas (VBA).

La lógica completa también está implementada en Python como verificación cruzada de los resultados del Excel.

## Tecnologías

Excel 365 · Power Query (lenguaje M) · VBA · Tablas dinámicas y segmentaciones · Python (verificación)

## Autor

Marcos — portfolio manager y desarrollador de herramientas financieras.

© 2026 Marcos. Todos los derechos reservados (ver [LICENSE](LICENSE)).
