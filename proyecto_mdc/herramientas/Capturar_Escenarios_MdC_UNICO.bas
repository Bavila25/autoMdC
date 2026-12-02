Attribute VB_Name = "CapturaEscenarios"
' ============================================================================
'  MdC ÚNICO BBVA Perú (Mg25) - Captura de fotos por escenario
'  Copia el bloque VIVO de FOTO_ESCENARIOS a la FOTO del escenario:
'    E6:I40   fees y deflactores del Anexo (35 líneas)
'    E45:E54  precio total por línea de servicio (10 LS)
'    E58:E67  margen por LS con que se tomó la foto
'  Con el margen guardado, las fotos se ajustan solas cuando cambia el margen.
'
'  Uso: Alt+F11 > Archivo > Importar archivo... > este .bas ; guardar como .xlsm
'       CapturarActivo : foto del escenario elegido en ESCENARIOS!C5
'       CapturarTodos  : recorre los 6 escenarios y captura todas las fotos
' ============================================================================
Option Explicit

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
        wsE.Range("C5").Value = wsE.Range("C12").Offset(k - 1, 0).Value
        CapturarEscenario k
    Next k
    wsE.Range("C5").Value = original
    Application.CalculateFull
    Application.ScreenUpdating = True
    MsgBox "Fotos actualizadas para los 6 escenarios.", vbInformation
End Sub

Private Sub CapturarEscenario(ByVal k As Long)
    Dim ws As Worksheet, c As Long
    Set ws = ThisWorkbook.Worksheets("FOTO_ESCENARIOS")
    Application.CalculateFull
    c = 11 + 5 * (k - 1)                                   ' columna K para el escenario 1
    ws.Cells(6, c).Resize(35, 5).Value = ws.Range("E6:I40").Value
    ws.Cells(45, c).Resize(10, 1).Value = ws.Range("E45:E54").Value
    ws.Cells(58, c).Resize(10, 1).Value = ws.Range("E58:E67").Value
End Sub
