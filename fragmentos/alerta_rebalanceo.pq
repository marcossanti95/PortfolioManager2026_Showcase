// Fragmento de la consulta CARTERAS (Power Query / M).
// Objetivo, ajuste y alerta por benchmark con banda de tolerancia configurable.
    Tolerancia = Excel.CurrentWorkbook(){[Name="TOLERANCIA"]}[Content]{0}[Column1],
    ...
    TotalAjustado = Table.AddColumn(SegregadoExpandido, "total_cartera_ajustada", each
        if [monto_segregado_total] = null then [total_cartera] else [total_cartera] - [monto_segregado_total], type number),
    MontoObjetivo = Table.AddColumn(TotalAjustado, "monto_objetivo", each [total_cartera_ajustada] * [pct_objetivo_final], type number),
    MontoAjuste = Table.AddColumn(MontoObjetivo, "monto_ajuste", each [monto_objetivo] - [monto_real], type number),
    Alerta = Table.AddColumn(MontoAjuste, "Alerta", each
        if [monto_ajuste] = null then null
        else if Number.Abs([monto_ajuste]) <= [total_cartera_ajustada] * Tolerancia then "OK"
        else if [monto_ajuste] > 0 then "COMPRAR"
        else if [BENCHMARK] = "LIQUIDEZ" then "DISTRIBUIR"   // la liquidez no se vende: se distribuye
        else "VENDER", type text),
