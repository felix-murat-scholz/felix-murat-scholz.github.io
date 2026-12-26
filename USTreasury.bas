Attribute VB_Name = "Module1"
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

