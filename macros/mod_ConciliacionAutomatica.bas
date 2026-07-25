Attribute VB_Name = "mod_ConciliacionAutomatica"
Option Explicit

' =============================================================================
' PROYECTO: Conciliación Analítica de Inventarios
' MÓDULO: mod_ConciliacionAutomatica.bas
' DESCRIPCIÓN: Macro para automatizar la auditoría de mermas y formato de alertas
' AUTOR: Edwin Contreras
' =============================================================================

Sub ProcesarConciliacion()
    Dim wsOrigen As Worksheet
    Dim ultimaFila As Long
    Dim i As Long
    Dim diferencia As Double
    Dim variacionPct As Double
    Dim contadorAlertas As Long
    
    ' Configuración de entorno para optimizar rendimiento
    With Application
        .ScreenUpdating = False
        .Calculation = xlCalculationManual
    End With
    
    Set wsOrigen = ThisWorkbook.Sheets("Conciliacion_Diaria")
    ultimaFila = wsOrigen.Cells(wsOrigen.Rows.Count, "A").End(xlUp).Row
    contadorAlertas = 0
    
    ' Recorrido de filas de datos (asumiendo encabezados en fila 1)
    For i = 2 To ultimaFila
        diferencia = wsOrigen.Cells(i, 6).Value      ' Columna F: diferencia_kg
        variacionPct = wsOrigen.Cells(i, 7).Value    ' Columna G: variacion_pct
        
        ' Regla de Negocio: Merma mayor al 1.5% o superior a 50 kg
        If diferencia < -50 Or variacionPct < -1.5 Then
            ' Resaltar fila con Merma Crítica (Rojo Claro)
            wsOrigen.Range(wsOrigen.Cells(i, 1), wsOrigen.Cells(i, 8)).Interior.Color = RGB(254, 226, 226)
            wsOrigen.Cells(i, 8).Value = "REVISAR: MERMA FUERA DE TOLERANCIA"
            wsOrigen.Cells(i, 8).Font.Bold = True
            wsOrigen.Cells(i, 8).Font.Color = RGB(185, 28, 28)
            contadorAlertas = contadorAlertas + 1
            
        ElseIf diferencia > 50 Or variacionPct > 1.5 Then
            ' Resaltar Sobrante Excesivo (Amarillo Suave)
            wsOrigen.Range(wsOrigen.Cells(i, 1), wsOrigen.Cells(i, 8)).Interior.Color = RGB(254, 243, 199)
            wsOrigen.Cells(i, 8).Value = "REVISAR: SOBRANTE ATÍPICO"
            wsOrigen.Cells(i, 8).Font.Bold = True
            wsOrigen.Cells(i, 8).Font.Color = RGB(180, 83, 9)
            
        Else
            ' Registro Dentro de Tolerancia (Verde Suave)
            wsOrigen.Cells(i, 8).Value = "CONCILIADO"
            wsOrigen.Cells(i, 8).Font.Color = RGB(21, 128, 61)
        End If
    Next i
    
    ' Restaurar configuración de Excel
    With Application
        .ScreenUpdating = True
        .Calculation = xlCalculationAutomatic
    End With
    
    ' Notificación final ejecutiva
    MsgBox "Proceso de conciliación completado con éxito." & vbCrLf & _
           "Total registros auditados: " & (ultimaFila - 1) & vbCrLf & _
           "Alertas por merma detectadas: " & contadorAlertas, vbInformation, "Auditoría de Inventarios"
End Sub
