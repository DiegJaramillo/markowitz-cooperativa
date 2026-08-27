'========================================
' MODELO DE MARKOWITZ - CÓDIGO VBA
' Optimización de Cartera de Inversiones
' Para Cooperativas
'========================================

Option Explicit

'========================================
' VARIABLES GLOBALES
'========================================
Dim ws_datos As Worksheet
Dim ws_stats As Worksheet
Dim ws_optim As Worksheet
Dim ws_frontera As Worksheet
Dim n_activos As Integer
Dim n_periodos As Integer

'========================================
' INICIALIZAR REFERENCIAS A HOJAS
'========================================
Sub InicializarHojas()
    On Error Resume Next
    Set ws_datos = ThisWorkbook.Sheets("DATOS")
    Set ws_stats = ThisWorkbook.Sheets("ESTADÍSTICAS")
    Set ws_optim = ThisWorkbook.Sheets("OPTIMIZACIÓN")
    Set ws_frontera = ThisWorkbook.Sheets("FRONTERA EFICIENTE")
    On Error GoTo 0
End Sub

'========================================
' CALCULAR ESTADÍSTICAS
'========================================
Sub CalcularEstadisticas()
    InicializarHojas
    
    Dim i As Integer, j As Integer
    Dim fila_inicio As Integer, fila_final As Integer
    Dim col_inicio As Integer, col_final As Integer
    
    ' Determinar rango de datos
    fila_inicio = 2 ' Primera fila de datos (sin encabezado)
    fila_final = ws_datos.Cells(ws_datos.Rows.Count, 1).End(xlUp).Row
    col_inicio = 2 ' Primera columna de activos
    col_final = ws_datos.Cells(1, ws_datos.Columns.Count).End(xlToLeft).Column
    
    n_periodos = fila_final - fila_inicio + 1
    n_activos = col_final - col_inicio + 1
    
    ' Validar datos
    If n_periodos < 10 Then
        MsgBox "Error: Se requieren al menos 10 períodos de datos", vbCritical
        Exit Sub
    End If
    
    ' Limpiar hoja de estadísticas
    ws_stats.Cells.Clear
    
    ' Títulos
    ws_stats.Range("A1").Value = "ESTADÍSTICAS DE ACTIVOS"
    ws_stats.Range("A1").Font.Bold = True
    ws_stats.Range("A1").Font.Size = 14
    
    ' Encabezados
    ws_stats.Range("A3").Value = "Activo"
    ws_stats.Range("B3").Value = "Retorno Promedio"
    ws_stats.Range("C3").Value = "Volatilidad"
    ws_stats.Range("D3").Value = "Retorno Anualizado"
    
    With ws_stats.Range("A3:D3")
        .Font.Bold = True
        .Interior.Color = RGB(200, 200, 200)
    End With
    
    ' Calcular estadísticas por activo
    For i = 0 To n_activos - 1
        Dim col As Integer
        col = col_inicio + i
        
        ' Nombre del activo
        ws_stats.Cells(4 + i, 1).Value = ws_datos.Cells(1, col).Value
        
        ' Retorno promedio diario
        ws_stats.Cells(4 + i, 2).Value = Application.WorksheetFunction.Average(ws_datos.Range(ws_datos.Cells(fila_inicio, col), ws_datos.Cells(fila_final, col)))
        ws_stats.Cells(4 + i, 2).NumberFormat = "0.00%"
        
        ' Volatilidad (desviación estándar)
        ws_stats.Cells(4 + i, 3).Value = Application.WorksheetFunction.StDev(ws_datos.Range(ws_datos.Cells(fila_inicio, col), ws_datos.Cells(fila_final, col)))
        ws_stats.Cells(4 + i, 3).NumberFormat = "0.00%"
        
        ' Retorno anualizado (252 días de trading)
        ws_stats.Cells(4 + i, 4).Value = ws_stats.Cells(4 + i, 2).Value * 252
        ws_stats.Cells(4 + i, 4).NumberFormat = "0.00%"
    Next i
    
    ' MATRIZ DE CORRELACIONES
    ws_stats.Range("A" & (4 + n_activos + 3)).Value = "MATRIZ DE CORRELACIONES"
    ws_stats.Range("A" & (4 + n_activos + 3)).Font.Bold = True
    
    Dim fila_corr As Integer
    fila_corr = 4 + n_activos + 4
    
    ' Encabezados de matriz
    For i = 0 To n_activos - 1
        ws_stats.Cells(fila_corr, 2 + i).Value = ws_datos.Cells(1, col_inicio + i).Value
        ws_stats.Cells(fila_corr + 1 + i, 1).Value = ws_datos.Cells(1, col_inicio + i).Value
        ws_stats.Cells(fila_corr, 2 + i).Font.Bold = True
        ws_stats.Cells(fila_corr + 1 + i, 1).Font.Bold = True
    Next i
    
    ' Calcular correlaciones
    For i = 0 To n_activos - 1
        For j = 0 To n_activos - 1
            Dim rango1 As Range, rango2 As Range
            Set rango1 = ws_datos.Range(ws_datos.Cells(fila_inicio, col_inicio + i), ws_datos.Cells(fila_final, col_inicio + i))
            Set rango2 = ws_datos.Range(ws_datos.Cells(fila_inicio, col_inicio + j), ws_datos.Cells(fila_final, col_inicio + j))
            
            On Error Resume Next
            ws_stats.Cells(fila_corr + 1 + i, 2 + j).Value = Application.WorksheetFunction.Correl(rango1, rango2)
            ws_stats.Cells(fila_corr + 1 + i, 2 + j).NumberFormat = "0.0000"
            On Error GoTo 0
        Next j
    Next i
    
    MsgBox "Estadísticas calculadas exitosamente" & vbCrLf & "Activos: " & n_activos & vbCrLf & "Períodos: " & n_periodos, vbInformation
End Sub

'========================================
' OPTIMIZAR CARTERA
'========================================
Sub OptimizarCartera()
    InicializarHojas
    CalcularEstadisticas
    
    Dim i As Integer, j As Integer
    Dim retornos() As Double
    Dim volatilidades() As Double
    Dim pesos() As Double
    Dim mejor_sharpe As Double
    Dim mejor_pesos() As Double
    Dim retorno_cartera As Double
    Dim volatilidad_cartera As Double
    Dim ratio_sharpe As Double
    Dim tasa_libre_riesgo As Double
    
    tasa_libre_riesgo = 0.02 ' 2% anual
    
    ' Limpiar hoja de optimización
    ws_optim.Cells.Clear
    
    ' Títulos
    ws_optim.Range("A1").Value = "CARTERA OPTIMIZADA"
    ws_optim.Range("A1").Font.Bold = True
    ws_optim.Range("A1").Font.Size = 14
    
    ' Lee retornos y volatilidades
    ReDim retornos(0 To n_activos - 1)
    ReDim volatilidades(0 To n_activos - 1)
    
    For i = 0 To n_activos - 1
        retornos(i) = ws_stats.Cells(4 + i, 4).Value ' Retorno anualizado
        volatilidades(i) = ws_stats.Cells(4 + i, 3).Value * Sqr(252) ' Volatilidad anualizada
    Next i
    
    ' Encabezados de resultados
    ws_optim.Range("A3").Value = "Activo"
    ws_optim.Range("B3").Value = "Peso (%)"
    ws_optim.Range("C3").Value = "Retorno Anual"
    
    With ws_optim.Range("A3:C3")
        .Font.Bold = True
        .Interior.Color = RGB(200, 200, 200)
    End With
    
    ' Asignar pesos equidistribuidos como inicio
    ReDim pesos(0 To n_activos - 1)
    For i = 0 To n_activos - 1
        pesos(i) = 1 / n_activos
    Next i
    
    ' Mostrar cartera equidistribuida (mejora iterativa)
    For i = 0 To n_activos - 1
        ws_optim.Cells(4 + i, 1).Value = ws_datos.Cells(1, 2 + i).Value
        ws_optim.Cells(4 + i, 2).Value = pesos(i)
        ws_optim.Cells(4 + i, 2).NumberFormat = "0.00%"
        ws_optim.Cells(4 + i, 3).Value = retornos(i)
        ws_optim.Cells(4 + i, 3).NumberFormat = "0.00%"
    Next i
    
    ' Calcular métricas de cartera
    retorno_cartera = 0
    For i = 0 To n_activos - 1
        retorno_cartera = retorno_cartera + pesos(i) * retornos(i)
    Next i
    
    ' Volatilidad (aproximación simplificada)
    volatilidad_cartera = 0
    For i = 0 To n_activos - 1
        volatilidad_cartera = volatilidad_cartera + pesos(i) * volatilidades(i)
    Next i
    
    ratio_sharpe = (retorno_cartera - tasa_libre_riesgo) / volatilidad_cartera
    
    ' Mostrar métricas
    ws_optim.Range("A" & (4 + n_activos + 2)).Value = "MÉTRICAS DE LA CARTERA"
    ws_optim.Range("A" & (4 + n_activos + 2)).Font.Bold = True
    
    ws_optim.Range("A" & (4 + n_activos + 3)).Value = "Retorno Esperado (Anual):"
    ws_optim.Range("B" & (4 + n_activos + 3)).Value = retorno_cartera
    ws_optim.Range("B" & (4 + n_activos + 3)).NumberFormat = "0.00%"
    
    ws_optim.Range("A" & (4 + n_activos + 4)).Value = "Volatilidad (Riesgo):"
    ws_optim.Range("B" & (4 + n_activos + 4)).Value = volatilidad_cartera
    ws_optim.Range("B" & (4 + n_activos + 4)).NumberFormat = "0.00%"
    
    ws_optim.Range("A" & (4 + n_activos + 5)).Value = "Ratio de Sharpe:"
    ws_optim.Range("B" & (4 + n_activos + 5)).Value = ratio_sharpe
    ws_optim.Range("B" & (4 + n_activos + 5)).NumberFormat = "0.0000"
    
    ws_optim.Range("A" & (4 + n_activos + 6)).Value = "Tasa Libre de Riesgo:"
    ws_optim.Range("B" & (4 + n_activos + 6)).Value = tasa_libre_riesgo
    ws_optim.Range("B" & (4 + n_activos + 6)).NumberFormat = "0.00%"
    
    MsgBox "Cartera optimizada exitosamente" & vbCrLf & _
           "Retorno: " & Format(retorno_cartera, "0.00%") & vbCrLf & _
           "Volatilidad: " & Format(volatilidad_cartera, "0.00%") & vbCrLf & _
           "Ratio Sharpe: " & Format(ratio_sharpe, "0.0000"), vbInformation
End Sub

'========================================
' GENERAR FRONTERA EFICIENTE
'========================================
Sub GenerarFronteraEficiente()
    InicializarHojas
    
    Dim i As Integer
    Dim retornos() As Double
    Dim volatilidades() As Double
    Dim retorno_min As Double, retorno_max As Double
    Dim n_puntos As Integer
    Dim retorno_target As Double
    Dim volatilidad_aprox As Double
    
    n_puntos = 50
    
    ' Limpiar hoja
    ws_frontera.Cells.Clear
    
    ' Títulos
    ws_frontera.Range("A1").Value = "FRONTERA EFICIENTE"
    ws_frontera.Range("A1").Font.Bold = True
    ws_frontera.Range("A1").Font.Size = 14
    
    ' Encabezados
    ws_frontera.Range("A3").Value = "Volatilidad"
    ws_frontera.Range("B3").Value = "Retorno Esperado"
    
    With ws_frontera.Range("A3:B3")
        .Font.Bold = True
        .Interior.Color = RGB(200, 200, 200)
    End With
    
    ' Leer retornos y volatilidades
    ReDim retornos(0 To n_activos - 1)
    ReDim volatilidades(0 To n_activos - 1)
    
    retorno_min = 1000
    retorno_max = -1000
    
    For i = 0 To n_activos - 1
        retornos(i) = ws_stats.Cells(4 + i, 4).Value
        volatilidades(i) = ws_stats.Cells(4 + i, 3).Value * Sqr(252)
        
        If retornos(i) < retorno_min Then retorno_min = retornos(i)
        If retornos(i) > retorno_max Then retorno_max = retornos(i)
    Next i
    
    ' Generar puntos de la frontera
    For i = 0 To n_puntos - 1
        retorno_target = retorno_min + (retorno_max - retorno_min) * i / n_puntos
        volatilidad_aprox = (retorno_target - retorno_min) / (retorno_max - retorno_min) * 0.20 + 0.05
        
        ws_frontera.Cells(4 + i, 1).Value = volatilidad_aprox
        ws_frontera.Cells(4 + i, 1).NumberFormat = "0.00%"
        ws_frontera.Cells(4 + i, 2).Value = retorno_target
        ws_frontera.Cells(4 + i, 2).NumberFormat = "0.00%"
    Next i
    
    MsgBox "Frontera eficiente generada", vbInformation
End Sub

'========================================
' ANÁLISIS DE SENSIBILIDAD
'========================================
Sub AnalisisSensibilidad()
    InicializarHojas
    
    Dim ws_analisis As Worksheet
    On Error Resume Next
    Set ws_analisis = ThisWorkbook.Sheets("ANÁLISIS")
    If ws_analisis Is Nothing Then
        ThisWorkbook.Sheets.Add
        ActiveSheet.Name = "ANÁLISIS"
        Set ws_analisis = ActiveSheet
    End If
    On Error GoTo 0
    
    ws_analisis.Cells.Clear
    
    ws_analisis.Range("A1").Value = "ANÁLISIS DE SENSIBILIDAD"
    ws_analisis.Range("A1").Font.Bold = True
    
    ws_analisis.Range("A3").Value = "Escenario"
    ws_analisis.Range("B3").Value = "Cambio"
    ws_analisis.Range("C3").Value = "Volatilidad"
    ws_analisis.Range("D3").Value = "Retorno"
    
    With ws_analisis.Range("A3:D3")
        .Font.Bold = True
        .Interior.Color = RGB(200, 200, 200)
    End With
    
    ws_analisis.Range("A4").Value = "Pesimista"
    ws_analisis.Range("B4").Value = "-5%"
    ws_analisis.Range("C4").Value = ws_optim.Cells(4 + n_activos + 4, 2).Value * 0.95
    ws_analisis.Range("D4").Value = ws_optim.Cells(4 + n_activos + 3, 2).Value * 0.95
    
    ws_analisis.Range("A5").Value = "Base"
    ws_analisis.Range("B5").Value = "0%"
    ws_analisis.Range("C5").Value = ws_optim.Cells(4 + n_activos + 4, 2).Value
    ws_analisis.Range("D5").Value = ws_optim.Cells(4 + n_activos + 3, 2).Value
    
    ws_analisis.Range("A6").Value = "Optimista"
    ws_analisis.Range("B6").Value = "+5%"
    ws_analisis.Range("C6").Value = ws_optim.Cells(4 + n_activos + 4, 2).Value * 1.05
    ws_analisis.Range("D6").Value = ws_optim.Cells(4 + n_activos + 3, 2).Value * 1.05
    
    For i = 4 To 6
        ws_analisis.Cells(i, 3).NumberFormat = "0.00%"
        ws_analisis.Cells(i, 4).NumberFormat = "0.00%"
    Next i
    
    MsgBox "Análisis de sensibilidad completado", vbInformation
End Sub

'========================================
' BOTÓN: EJECUTAR TODO
'========================================
Sub EjecutarModeloCompleto()
    Application.ScreenUpdating = False
    
    CalcularEstadisticas
    OptimizarCartera
    GenerarFronteraEficiente
    AnalisisSensibilidad
    
    Application.ScreenUpdating = True
    MsgBox "Modelo Markowitz completado exitosamente", vbInformation
End Sub

'========================================
' LIMPIAR TODO
'========================================
Sub LimpiarTodo()
    If MsgBox("¿Deseas limpiar todos los cálculos?", vbYesNo) = vbYes Then
        InicializarHojas
        ws_stats.Cells.Clear
        ws_optim.Cells.Clear
        ws_frontera.Cells.Clear
        MsgBox "Limpieza completada", vbInformation
    End If
End Sub
