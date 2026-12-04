// Fragmento de la consulta SALIDA OPERAR ACTIVOS (Power Query / M).
// El ajuste del benchmark se reparte entre los activos según su peso actual dentro del benchmark.
    Peso = Table.AddColumn(TotalBenchExp, "peso_activo_en_benchmark", each [#"Valuación OK"] / [monto_benchmark], type number),
    ...
    MontoActivo = Table.AddColumn(SumaPctExp, "Monto_Ajuste_Activo", each
        if [Alerta] = "OK" then 0 else [monto_ajuste_benchmark] * [peso_activo_en_benchmark], type number),
