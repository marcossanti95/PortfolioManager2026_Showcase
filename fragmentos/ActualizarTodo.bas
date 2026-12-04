' Fragmento de modAPM.bas (VBA): actualiza las consultas en primer plano y luego las tablas dinámicas.
Public Sub ActualizarTodo()
    Dim cn As WorkbookConnection, pc As PivotCache, t As Double
    t = Timer
    On Error GoTo Fallo
    Application.ScreenUpdating = False
    Application.StatusBar = "Actualizando consultas Power Query..."

    ' Las consultas corren en primer plano para que las dinámicas lean datos nuevos
    For Each cn In ThisWorkbook.Connections
        If cn.Type = xlConnectionTypeOLEDB Then
            cn.OLEDBConnection.BackgroundQuery = False
            cn.Refresh
        End If
    Next cn

    Application.StatusBar = "Actualizando tablas dinámicas..."
    For Each pc In ThisWorkbook.PivotCaches
        pc.Refresh
    Next pc

    Application.StatusBar = False
    Application.ScreenUpdating = True
    MsgBox "Listo en " & Format(Timer - t, "0.0") & " s." & vbCrLf & _
           ResumenOrdenes(), vbInformation, "APM 2.0"
    Exit Sub
Fallo:
    Application.StatusBar = False
    Application.ScreenUpdating = True
    MsgBox "Error al actualizar: " & Err.Description, vbExclamation, "APM 2.0"
End Sub
