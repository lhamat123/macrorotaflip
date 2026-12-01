Attribute VB_Name = "RotaFlip"
' ============================================================
'  RotaFlip.bas — Macro para Microsoft Word
'  Autor   : lhamat123
'  Repo    : https://github.com/lhamat123/macrorotaflip
'  Web     : https://lhamat123.github.io/macrorotaflip
'  Licencia: MIT
' ============================================================
'  Qué hace:
'    1. Rota 180° TODAS las imágenes del documento activo.
'    2. Las invierte horizontalmente (espejo / flip).
'    Compatible con imágenes flotantes (Shape) e in-line
'    (InlineShape), incluyendo las pegadas desde portapapeles.
' ============================================================

Sub RotarEInvertirTodasLasImagenes()
    Dim oShape      As Shape
    Dim oInline     As InlineShape
    Dim oConvertida As Shape
    Dim total       As Integer
    total = 0

    ' ── Imágenes flotantes (Shape) ──────────────────────────
    ' No se filtra por tipo para cubrir OLE, pegadas, etc.
    For Each oShape In ActiveDocument.Shapes
        On Error Resume Next
        oShape.Rotation = oShape.Rotation + 180
        oShape.Flip msoFlipHorizontal
        If Err.Number = 0 Then total = total + 1
        Err.Clear
        On Error GoTo 0
    Next oShape

    ' ── Imágenes en línea (InlineShape) ─────────────────────
    ' El bucle va al revés (Step -1) porque al convertir una
    ' imagen inline a Shape la colección se reduce en 1 y si
    ' fuera hacia adelante saltaría índices.
    Dim i As Integer
    For i = ActiveDocument.InlineShapes.Count To 1 Step -1
        On Error Resume Next
        Set oConvertida = ActiveDocument.InlineShapes(i).ConvertToShape
        oConvertida.Rotation = oConvertida.Rotation + 180
        oConvertida.Flip msoFlipHorizontal
        If Err.Number = 0 Then total = total + 1
        Err.Clear
        On Error GoTo 0
    Next i

    MsgBox "Listo. Se procesaron " & total & " imagen(es).", vbInformation

End Sub

' ── Versión para imagen seleccionada (una sola) ─────────────
Sub RotarEInvertirImagenSeleccionada()
    Dim oShape As Shape

    If Selection.ShapeRange.Count > 0 Then
        Set oShape = Selection.ShapeRange(1)
        oShape.Rotation = oShape.Rotation + 180
        oShape.Flip msoFlipHorizontal
        MsgBox "Listo (imagen flotante).", vbInformation
        Exit Sub
    End If

    If Selection.InlineShapes.Count > 0 Then
        Set oShape = Selection.InlineShapes(1).ConvertToShape
        oShape.Rotation = oShape.Rotation + 180
        oShape.Flip msoFlipHorizontal
        MsgBox "Listo (imagen en línea convertida).", vbInformation
        Exit Sub
    End If

    MsgBox "No se detectó ninguna imagen seleccionada." & Chr(13) & _
           "Haz clic directamente sobre la imagen.", vbExclamation
End Sub
