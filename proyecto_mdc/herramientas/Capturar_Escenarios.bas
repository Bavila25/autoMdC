Attribute VB_Name = "CapturaEscenarios"
' ============================================================================
'  MdC BBVA Peru - Modelo consolidado de escenarios
'  Captura el bloque VIVO (FOTO_ESCENARIOS!E6:I40) en la FOTO de cada escenario.
'
'  Uso: Alt+F11 > Archivo > Importar archivo... > este .bas
'       Guardar el libro como .xlsm
'       CapturarActivo : fija la foto del escenario elegido en ESCENARIOS!C5
'       CapturarTodos  : recorre los 6 escenarios, recalcula y fija las 6 fotos
' ============================================================================
Option Explicit

Private Const FILA_INI As Long = 6
Private Const N_LINEAS As Long = 35

Public Sub CapturarActivo()
    Dim k As Long
    k = ThisWorkbook.Worksheets("ESCENARIOS").Range("D5").Value
    CapturarEscenario k
    MsgBox "Foto del escenario " & k & " actualizada.", vbInformation
End Sub

Public Sub CapturarTodos()
    Dim wsE As Worksheet, original As Variant, k As Long
    Set wsE = ThisWorkbook.Worksheets("ESCENARIOS")
    original = wsE.Range("C5").Value
    Application.ScreenUpdating = False
    For k = 1 To 6
        wsE.Range("C5").Value = wsE.Range("C9").Offset(k - 1, 0).Value
        CapturarEscenario k
    Next k
    wsE.Range("C5").Value = original
    Application.CalculateFull
    Application.ScreenUpdating = True
    MsgBox "Fotos actualizadas para los 6 escenarios.", vbInformation
End Sub

Private Sub CapturarEscenario(ByVal k As Long)
    Dim wsF As Worksheet
    Set wsF = ThisWorkbook.Worksheets("FOTO_ESCENARIOS")
    Application.CalculateFull
    ' bloque FOTO del escenario k: empieza en la columna K y ocupa 5 columnas por escenario
    wsF.Cells(FILA_INI, 11 + 5 * (k - 1)).Resize(N_LINEAS, 5).Value = _
        wsF.Cells(FILA_INI, 5).Resize(N_LINEAS, 5).Value
End Sub
