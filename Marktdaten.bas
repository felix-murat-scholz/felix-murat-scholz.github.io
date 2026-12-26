Attribute VB_Name = "Marktdaten"
Option Explicit

Public Sub RiskFreeLaden()
    Dim ws As Worksheet, d(5) As Object, codes As Variant
    Dim endD As Date, startW As Date, fromD As Date, m As Date
    Dim i As Long, n As Long, r As Long, k As Long, geladen As Long
    Dim key As Variant
    Dim out(1 To 400, 1 To 7) As Variant

    Set ws = ThisWorkbook.Worksheets("Risk-free Rate")
    Application.Calculate
    endD = ws.Range("C17").Value
    startW = ws.Range("C18").Value
    fromD = startW
    If ws.Range("B75").Value - 31 < fromD Then fromD = ws.Range("B75").Value - 31

    codes = Array("B0", "B1", "B2", "B3", "T1", "T2")
    For i = 0 To 5
        Set d(i) = Lade(ws.Range("C68").Value & "D.I.ZST." & codes(i) & _
            ".EUR.S1311.B.A604._Z.R.A.A._Z._Z.A?format=csv&lang=en&startPeriod=" & _
            Format(fromD, "yyyy-mm-dd") & "&endPeriod=" & Format(endD, "yyyy-mm-dd"))
        If d(i) Is Nothing Then MsgBox "Abruf fehlgeschlagen: " & codes(i): Exit Sub
    Next i

    For Each key In d(0).Keys
        If key > CLng(startW) And key <= CLng(endD) Then
            If Komplett(d, key) Then
                n = n + 1
                If n > 400 Then MsgBox "Mehr als 400 Tage, Fenster verkleinern.": Exit Sub
                out(n, 1) = CDate(key)
                For i = 0 To 5
                    out(n, i + 2) = d(i)(key)
                Next i
            End If
        End If
    Next key
    If n = 0 Then MsgBox "Keine Daten im Fenster.": Exit Sub

    ws.Range("N7:T406").ClearContents
    ws.Range("N7:T406").Value = out
    ws.Range("C69").Value = Now

    ' Monatstabelle: letzter Handelstag je Monatsende (121 Monate)
    ws.Range("C75:C195,G75:L195").ClearContents
    For r = 75 To 195
        m = ws.Cells(r, 2).Value
        If m <= endD Then
            For k = 0 To 10
                key = CLng(m) - k
                If Komplett(d, key) Then
                    ws.Cells(r, 3).Value = CDate(key)
                    For i = 0 To 5
                        ws.Cells(r, 7 + i).Value = d(i)(key)
                    Next i
                    geladen = geladen + 1
                    Exit For
                End If
            Next k
        End If
    Next r

    Application.Calculate
    MsgBox n & " Handelstage und " & geladen & " Monate geladen. " & ws.Range("C21").Value
End Sub

Private Function Lade(url As String) As Object
    Dim h As Object, dic As Object, z As Variant, p As Variant, s As String
    On Error GoTo Fehler
    Set h = CreateObject("MSXML2.XMLHTTP.6.0")
    h.Open "GET", url, False
    h.send
    If h.Status <> 200 Then Exit Function
    Set dic = CreateObject("Scripting.Dictionary")
    For Each z In Split(Replace(h.responseText, vbCr, ""), vbLf)
        s = Replace(z, """", "")
        If s Like "####-##-##[;,]*" Then
            p = Split(s, Mid(s, 11, 1))
            If p(1) <> "." And p(1) <> "" Then
                dic(CLng(DateSerial(Left(p(0), 4), Mid(p(0), 6, 2), Right(p(0), 2)))) = Val(Replace(p(1), ",", "."))
            End If
        End If
    Next z
    If dic.Count > 0 Then Set Lade = dic
Fehler:
End Function

Private Function Komplett(d() As Object, key As Variant) As Boolean
    Dim i As Long
    For i = 0 To 5
        If Not d(i).Exists(CLng(key)) Then Exit Function
    Next i
    Komplett = True
End Function
Public Sub USTreasury_Laden()
    Dim ws As Worksheet, http As Object
    Dim url As String, serie As String, zeilen() As String, teile() As String
    Dim monat As Variant, mDat(1 To 121, 1 To 1) As Variant, mWert(1 To 121, 1 To 1) As Variant
    Dim tag(1 To 500, 1 To 2) As Variant
    Dim i As Long, r As Long, n As Long, treffer As Long
    Dim stichtag As Date, startF As Date, d As Date, erster As Date
    Dim wert As Double, letztesDatum As Date, letzterWert As Double

    On Error GoTo Fehler
    Set ws = ThisWorkbook.Worksheets("Risk-free Rate")
    Application.Calculate
    serie = ws.Range("J12").Value
    stichtag = ws.Range("C17").Value
    startF = ws.Range("C18").Value
    monat = ws.Range("B205:B325").Value
    erster = monat(1, 1)

    url = "https://fred.stlouisfed.org/graph/fredgraph.csv?id=" & serie & _
          "&cosd=" & Format$(DateSerial(Year(erster), Month(erster), 1), "yyyy-mm-dd") & _
          "&coed=" & Format$(stichtag, "yyyy-mm-dd")
    Set http = CreateObject("MSXML2.XMLHTTP.6.0")
    http.Open "GET", url, False
    http.send
    If http.Status <> 200 Then Err.Raise vbObjectError + 1, , "HTTP-Status " & http.Status
    zeilen = Split(Replace(http.responseText, vbCr, ""), vbLf)
    If InStr(1, zeilen(0), serie, vbTextCompare) = 0 Then Err.Raise vbObjectError + 2, , "Unerwartete Antwort"

    For i = 1 To UBound(zeilen)
        teile = Split(zeilen(i), ",")
        If UBound(teile) = 1 Then
            If teile(1) <> "." And teile(1) <> "" Then
                d = DateSerial(Val(Left$(teile(0), 4)), Val(Mid$(teile(0), 6, 2)), Val(Mid$(teile(0), 9, 2)))
                wert = Val(teile(1)) / 100
                If d <= stichtag Then
                    For r = 1 To 121
                        If Year(monat(r, 1)) = Year(d) And Month(monat(r, 1)) = Month(d) Then
                            mDat(r, 1) = d
                            mWert(r, 1) = wert
                        End If
                    Next r
                    letztesDatum = d
                    letzterWert = wert
                    If d > startF And n < 500 Then
                        n = n + 1
                        tag(n, 1) = d
                        tag(n, 2) = wert
                    End If
                End If
            End If
        End If
    Next i

    For r = 1 To 121
        If Not IsEmpty(mWert(r, 1)) Then treffer = treffer + 1
    Next r
    If treffer < 60 Then Err.Raise vbObjectError + 3, , "Nur " & treffer & " Monate erhalten, nichts geschrieben."

    ws.Range("C205:C325").Value = mDat
    ws.Range("D205:D325").Value = mWert
    ws.Range("G205:H704").Value = tag
    ws.Range("J13").Value = treffer
    ws.Range("J14").Value = letztesDatum
    ws.Range("J15").Value = letzterWert
    ws.Range("J16").Value = Now
    MsgBox n & " Handelstage und " & treffer & " Monate geladen (" & serie & ").", vbInformation
    Exit Sub
Fehler:
    MsgBox "US-Daten konnten nicht geladen werden: " & Err.Description, vbExclamation
End Sub


