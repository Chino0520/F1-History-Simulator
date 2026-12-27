Attribute VB_Name = "SimulatoreF1"
Option Explicit

Const R0 As Long = 7
Const R1 As Long = 46
Const CT As Long = 7
Const CP As Long = 32

Function NGare(ws As Worksheet) As Long
    NGare = Application.WorksheetFunction.CountA(ws.Range("B51:B74"))
End Function

Function ProssimaGara(ws As Worksheet) As Long
    Dim n As Long
    For n = 1 To NGare(ws)
        If Application.WorksheetFunction.CountA(ws.Range(ws.Cells(R0, CP + n - 1), ws.Cells(R1, CP + n - 1))) = 0 Then
            ProssimaGara = n
            Exit Function
        End If
    Next n
    ProssimaGara = 0
End Function

Function Normale() As Double
    Normale = Sqr(-2 * Log(1 - Rnd)) * Cos(6.283185307 * Rnd)
End Function

Sub SimulaGaraN(ws As Worksheet, n As Long)
    Dim i As Long, j As Long, c As Long, tmpI As Long, pos As Long
    Dim pBase As Double, sigma As Double, wP As Double
    Dim tov As Variant, forza As Double, tmpS As Double, tb As Boolean
    Dim idx(1 To 40) As Long, sc(1 To 40) As Double, fuori(1 To 40) As Boolean

    pBase = ws.Range("B3").Value
    sigma = ws.Range("D3").Value
    wP = ws.Range("F3").Value

    For i = R0 To R1
        If ws.Cells(i, 1).Value <> "" And ws.Cells(i, CT + n - 1).Value <> "" Then
            c = c + 1
            idx(c) = i
            tov = Application.VLookup(ws.Cells(i, CT + n - 1).Value, ws.Range("I51:J75"), 2, False)
            If IsError(tov) Then tov = 50
            forza = wP * ws.Cells(i, 3).Value + (1 - wP) * tov
            sc(c) = forza + Normale() * sigma
            fuori(c) = (Rnd < pBase * (1.5 - tov / 100))
        End If
    Next i

    For i = 1 To c - 1
        For j = i + 1 To c
            If sc(j) > sc(i) Then
                tmpS = sc(i): sc(i) = sc(j): sc(j) = tmpS
                tmpI = idx(i): idx(i) = idx(j): idx(j) = tmpI
                tb = fuori(i): fuori(i) = fuori(j): fuori(j) = tb
            End If
        Next j
    Next i

    pos = 0
    For i = 1 To c
        If fuori(i) Then
            ws.Cells(idx(i), CP + n - 1).Value = "RIT"
        Else
            pos = pos + 1
            ws.Cells(idx(i), CP + n - 1).Value = pos
        End If
    Next i
End Sub

Sub SimulaGara()
    Dim ws As Worksheet
    Dim n As Long
    Set ws = ActiveSheet
    n = ProssimaGara(ws)
    If n = 0 Then
        MsgBox "Stagione gia completata (o calendario vuoto)."
    Else
        Randomize
        SimulaGaraN ws, n
    End If
End Sub

Sub SimulaStagione()
    Dim ws As Worksheet
    Dim n As Long
    Set ws = ActiveSheet
    Randomize
    n = ProssimaGara(ws)
    Do While n > 0
        SimulaGaraN ws, n
        n = ProssimaGara(ws)
    Loop
End Sub

Sub AzzeraStagione()
    Dim ws As Worksheet
    Set ws = ActiveSheet
    If MsgBox("Cancellare tutti i risultati di questa stagione?", vbYesNo) = vbYes Then
        ws.Range(ws.Cells(R0, CP), ws.Cells(R1, CP + 23)).ClearContents
    End If
End Sub

Sub SimulaTutteLeStagioni()
    Dim ws As Worksheet
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    For Each ws In ThisWorkbook.Worksheets
        If IsNumeric(ws.Name) Then
            If NGare(ws) > 0 Then
                ws.Activate
                SimulaStagione
            End If
        End If
    Next ws
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
End Sub

Sub AggiungiPulsanti()
    Dim ws As Worksheet
    Dim b As Object
    For Each ws In ThisWorkbook.Worksheets
        If IsNumeric(ws.Name) Or ws.Name = "Modello" Then
            ws.Buttons.Delete
            Set b = ws.Buttons.Add(ws.Range("B1").Left, ws.Range("A2").Top + 14, 110, 22)
            b.Caption = "Simula gara"
            b.OnAction = "SimulaGara"
            Set b = ws.Buttons.Add(ws.Range("B1").Left + 120, ws.Range("A2").Top + 14, 110, 22)
            b.Caption = "Simula stagione"
            b.OnAction = "SimulaStagione"
            Set b = ws.Buttons.Add(ws.Range("B1").Left + 240, ws.Range("A2").Top + 14, 110, 22)
            b.Caption = "Azzera"
            b.OnAction = "AzzeraStagione"
        End If
    Next ws
    MsgBox "Pulsanti aggiunti."
End Sub
