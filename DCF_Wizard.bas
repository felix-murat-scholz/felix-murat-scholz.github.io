Attribute VB_Name = "DCF_Wizard"
Option Explicit

Private Const INP As String = "Inputs"
Private Const P_FIRST As Long = 60
Private Const P_LAST As Long = 79
Private Const P_COLS As Long = 23   ' Spalten B bis X

Public Sub WizardKnopfAnlegen()
    Dim ws As Worksheet, s As Shape
    Set ws = ThisWorkbook.Worksheets(INP)
    On Error Resume Next
    ws.Shapes("btnDCFWizard").Delete
    On Error GoTo 0
    Set s = ws.Shapes.AddShape(5, ws.Range("F3").Left, ws.Range("F3").Top, 170, 30)
    s.Name = "btnDCFWizard"
    s.Fill.ForeColor.RGB = RGB(31, 56, 100)
    s.Line.Visible = False
    With s.TextFrame2.TextRange
        .Text = "DCF-Wizard starten"
        .Font.Size = 12
        .Font.Bold = True
        .Font.Fill.ForeColor.RGB = RGB(255, 255, 255)
        .ParagraphFormat.Alignment = 2
    End With
    s.TextFrame2.VerticalAnchor = 3
    s.OnAction = "StartWizard"
End Sub

Public Sub StartWizard()
    Dim c As String
    Do
        c = InputBox("Schritt waehlen (Reihenfolge 1 bis 6):" & vbCrLf & vbCrLf & _
            "1  Sicherungskopie und neue Firma" & vbCrLf & _
            "2  Vorlagen und KI-Prompts erzeugen" & vbCrLf & _
            "3  Abschluesse aus CSV importieren" & vbCrLf & _
            "4  Peers aus CSV importieren" & vbCrLf & _
            "5  Risikofreien Zins laden" & vbCrLf & _
            "6  Neu berechnen und pruefen", "DCF-Wizard")
        Select Case Trim$(c)
            Case "": Exit Sub
            Case "1": NeueFirma
            Case "2": VorlagenErzeugen
            Case "3": AbschlussImport
            Case "4": PeerImport
            Case "5": ZinsLaden
            Case "6": Pruefen
        End Select
    Loop
End Sub

' ---------- 1: Stammdaten ----------
Private Sub NeueFirma()
    Dim ws As Worksheet, cells_, txt, typ, i As Long, v As String, neu(8) As Variant
    Set ws = ThisWorkbook.Worksheets(INP)
    If ThisWorkbook.Path <> "" Then
        ThisWorkbook.SaveCopyAs ThisWorkbook.Path & Application.PathSeparator & _
            "Backup_" & Format(Now, "yyyymmdd_hhnnss") & "_" & ThisWorkbook.Name
    End If
    cells_ = Array("D7", "D8", "D9", "D10", "D11", "D12", "D13", "D15", "D16")
    txt = Array("Firmenname", "Ticker (z.B. XETR:BEI)", "Waehrung und Einheit (z.B. EUR m)", _
        "Rechnungslegung (IFRS oder HGB)", "Abschlussart (Consolidated oder Standalone)", _
        "Veroeffentlichung letzter Abschluss (JJJJ-MM-TT)", "Bewertungsstichtag (JJJJ-MM-TT, leer = 31.12.)", _
        "Stammaktien in Mio (Dezimalpunkt)", "Vorzugsaktien in Mio (0 = keine)")
    typ = Array("t", "t", "t", "t", "t", "d", "d", "n", "n")
    For i = 0 To 8
        v = InputBox(txt(i), "Stammdaten " & (i + 1) & " von 9", AlsText(ws.Range(cells_(i)).Value))
        If StrPtr(v) = 0 Then Exit Sub
        v = Trim$(v)
        If v = "" Then
            neu(i) = Empty
        ElseIf typ(i) = "d" Then
            If Not v Like "####-##-##" Then MsgBox "Datum bitte als JJJJ-MM-TT. Nichts geaendert.": Exit Sub
            neu(i) = DateSerial(Val(Left$(v, 4)), Val(Mid$(v, 6, 2)), Val(Right$(v, 2)))
        ElseIf typ(i) = "n" Then
            If Not IstZahl(v) Then MsgBox "Zahl mit Dezimalpunkt erwartet. Nichts geaendert.": Exit Sub
            neu(i) = Val(v)
        Else
            neu(i) = v
        End If
    Next i
    For i = 0 To 8
        ws.Range(cells_(i)).Value = neu(i)
    Next i
    If MsgBox("Firmenspezifische Annahmen leeren (Prognosetreiber, Notizen, Kurs-Override)?" & vbCrLf & _
        "Leere Treiber = historischer Median.", vbYesNo + vbQuestion) = vbYes Then
        ws.Range("D17:D18,D119:H129,J119:J129,D156:D157").ClearContents
    End If
    MsgBox "Fertig. ERP, Credit Spread, Benchmarks, Wachstum, Steuersatz und Quellen (D53:D56) bitte selbst pruefen."
End Sub

' ---------- 2: Vorlagen und Prompts ----------
Private Sub VorlagenErzeugen()
    Dim ordner As String, ws As Worksheet, jahr As String, j As Long, r As Long, k As Long
    Dim csv As String, p As String, kopf As String
    With Application.FileDialog(4)
        .Title = "Ordner fuer Vorlagen und Prompts"
        If .Show <> -1 Then Exit Sub
        ordner = .SelectedItems(1) & Application.PathSeparator
    End With
    jahr = InputBox("Letztes Geschaeftsjahr mit Abschluss (JJJJ)", "Vorlagen", CStr(Year(Date) - 1))
    If Not jahr Like "####" Then Exit Sub
    Set ws = Quellblatt()
    If ws Is Nothing Then Exit Sub

    csv = "Zeile;Position"
    For j = 5 To 0 Step -1
        csv = csv & ";" & (Val(jahr) - j)
    Next j
    kopf = csv
    For r = 9 To 130
        If IstPosition(ws, r) Then
            csv = csv & vbCrLf & r & ";" & Replace(CStr(ws.Cells(r, 2).Value), ";", ",") & String$(6, ";")
        End If
    Next r
    Schreibe ordner & "Vorlage_Abschluss.csv", csv

    p = "Fill the CSV below from the attached annual reports of " & ThisWorkbook.Worksheets(INP).Range("D7").Value & "." & vbCrLf & _
        "Rules: " & ThisWorkbook.Worksheets(INP).Range("D10").Value & ", " & ThisWorkbook.Worksheets(INP).Range("D11").Value & _
        " figures in millions of reporting currency. Decimal point, no thousands separators. Separator ';'. " & _
        "Expenses and income taxes negative. Balance sheet items positive. Use the latest restated figure. " & _
        "Not reported = leave empty, never estimate. Keep rows, row numbers and header unchanged. " & _
        "Check that assets = equity + liabilities per year. Return only the CSV, then a list: row, year, report, page." & vbCrLf & vbCrLf & csv
    Schreibe ordner & "Prompt_Abschluss.txt", p

    kopf = ""
    For k = 2 To 24
        kopf = kopf & IIf(k > 2, ";", "") & ThisWorkbook.Worksheets(INP).Cells(59, k).Value
    Next k
    Schreibe ordner & "Vorlage_Peers.csv", kopf

    p = "Build a peer CSV for " & ThisWorkbook.Worksheets(INP).Range("D7").Value & " from the attached annual reports (max " & (P_LAST - P_FIRST + 1) & " peers)." & vbCrLf & _
        "Rules: one row per company, header unchanged, separator ';', no ';' inside fields, decimal point, no thousands separators. " & _
        "Amounts in millions of the peer's currency. Shares in millions. Tax rate as decimal. Dates YYYY-MM-DD. " & _
        "Include and Non-op verified: Yes or No. Peer ID = exchange:ticker. Source = URL. " & _
        "Market cap only with its date and source. Unknown = leave empty, never estimate. Return only the CSV." & vbCrLf & vbCrLf & kopf
    Schreibe ordner & "Prompt_Peers.txt", p
    MsgBox "4 Dateien gespeichert. Prompt-Datei samt Abschluessen an die KI geben, Antwort als CSV (UTF-8) speichern."
End Sub

' ---------- 3: Abschluesse ----------
Private Sub AbschlussImport()
    Dim z, f, ws As Worksheet, i As Long, j As Long, r As Long, n As Long, s As String
    z = LeseCsv()
    If IsEmpty(z) Then Exit Sub
    Set ws = Quellblatt()
    If ws Is Nothing Then Exit Sub
    f = Split(z(0), ";")
    If UBound(f) <> 7 Or f(0) <> "Zeile" Then MsgBox "Falsche Kopfzeile.": Exit Sub
    For j = 2 To 7
        If Val(f(j)) <> Val(f(2)) + j - 2 Then MsgBox "Jahre muessen fortlaufend sein.": Exit Sub
    Next j
    ' erst alles pruefen, dann schreiben
    For i = 1 To UBound(z)
        If Trim$(z(i)) <> "" Then
            f = Split(z(i), ";")
            If UBound(f) <> 7 Then MsgBox "CSV-Zeile " & (i + 1) & ": 8 Felder erwartet.": Exit Sub
            r = Val(f(0))
            If r < 9 Or r > 130 Then MsgBox "CSV-Zeile " & (i + 1) & ": ungueltige Zeilennummer.": Exit Sub
            If Not IstPosition(ws, r) Or Trim$(f(1)) <> Replace(CStr(ws.Cells(r, 2).Value), ";", ",") Then
                MsgBox "CSV-Zeile " & (i + 1) & ": Position passt nicht zu Blattzeile " & r & ".": Exit Sub
            End If
            For j = 2 To 7
                s = Trim$(f(j))
                If s <> "" And Not IstZahl(s) Then MsgBox "CSV-Zeile " & (i + 1) & ": keine Zahl: " & s: Exit Sub
            Next j
        End If
    Next i
    If MsgBox("Alle Werte in '" & ws.Name & "' werden ersetzt. Fortfahren?", vbYesNo + vbExclamation) <> vbYes Then Exit Sub
    For r = 9 To 130
        If IstPosition(ws, r) Then
            For j = 4 To 9
                If IstEingabe(ws.Cells(r, j)) Then ws.Cells(r, j).ClearContents
            Next j
        End If
    Next r
    f = Split(z(0), ";")
    ws.Range("D7").Value = Val(f(2))
    For i = 1 To UBound(z)
        If Trim$(z(i)) <> "" Then
            f = Split(z(i), ";")
            r = Val(f(0))
            For j = 2 To 7
                s = Trim$(f(j))
                If s <> "" And IstEingabe(ws.Cells(r, j + 2)) Then ws.Cells(r, j + 2).Value = Val(s): n = n + 1
            Next j
        End If
    Next i
    Application.Calculate
    MsgBox n & " Werte importiert. Stichproben gegen die Berichte pruefen."
End Sub

' ---------- 4: Peers ----------
Private Sub PeerImport()
    Dim z, f, ws As Worksheet, i As Long, k As Long, n As Long, s As String
    Dim d(1 To 20, 1 To P_COLS) As Variant
    z = LeseCsv()
    If IsEmpty(z) Then Exit Sub
    Set ws = ThisWorkbook.Worksheets(INP)
    f = Split(z(0), ";")
    If UBound(f) <> P_COLS - 1 Or Sauber(f(0)) <> CStr(ws.Range("B59").Value) Then MsgBox "Falsche Kopfzeile.": Exit Sub
    For i = 1 To UBound(z)
        If Trim$(z(i)) <> "" Then
            f = Split(z(i), ";")
            If UBound(f) <> P_COLS - 1 Then MsgBox "CSV-Zeile " & (i + 1) & ": " & P_COLS & " Felder erwartet.": Exit Sub
            n = n + 1
            If n > P_LAST - P_FIRST + 1 Then MsgBox "Zu viele Peers.": Exit Sub
            For k = 0 To P_COLS - 1
                s = Sauber(f(k))
                If s = "" Then
                    d(n, k + 1) = Empty
                ElseIf s Like "####-##-##" Then
                    d(n, k + 1) = DateSerial(Val(Left$(s, 4)), Val(Mid$(s, 6, 2)), Val(Right$(s, 2)))
                ElseIf IstZahl(s) Then
                    d(n, k + 1) = Val(s)
                Else
                    ' Zahlenspalten: E,F,J-Q,T,U
                    Select Case k + 2
                        Case 5, 6, 10 To 17, 20, 21
                            MsgBox "CSV-Zeile " & (i + 1) & ": keine Zahl: " & s: Exit Sub
                    End Select
                    d(n, k + 1) = s
                End If
            Next k
        End If
    Next i
    If n = 0 Then MsgBox "Keine Peers gefunden.": Exit Sub
    If MsgBox("Peerliste durch " & n & " Peers ersetzen?", vbYesNo + vbExclamation) <> vbYes Then Exit Sub
    ws.Range("B" & P_FIRST & ":X" & P_LAST).ClearContents
    For i = 1 To n
        For k = 1 To P_COLS
            ws.Cells(P_FIRST + i - 1, k + 1).Value = d(i, k)
        Next k
    Next i
    Application.Calculate
    MsgBox n & " Peers importiert."
End Sub

' ---------- 5 und 6 ----------
Private Sub ZinsLaden()
    Select Case UCase$(Left$(ThisWorkbook.Worksheets(INP).Range("D9").Value, 3))
        Case "EUR": RiskFreeLaden
        Case "USD": USTreasury_Laden
        Case Else: MsgBox "Nur EUR und USD automatisch. Zins in Inputs D19 eintragen.": Exit Sub
    End Select
    Application.Calculate
    MsgBox "Stand Inputs D20: " & Format(ThisWorkbook.Worksheets(INP).Range("D20").Value, "0.00%")
End Sub

Private Sub Pruefen()
    Application.CalculateFull
    ThisWorkbook.Worksheets("Model Checks").Activate
    MsgBox ThisWorkbook.Worksheets("Valuation Summary").Range("B6").Text
End Sub

' ---------- Hilfen ----------
Private Function Quellblatt() As Worksheet
    Select Case UCase$(Trim$(ThisWorkbook.Worksheets(INP).Range("D10").Value))
        Case "IFRS": Set Quellblatt = ThisWorkbook.Worksheets("Source IFRS")
        Case "HGB": Set Quellblatt = ThisWorkbook.Worksheets("Source HGB")
        Case Else: MsgBox "Inputs D10 muss IFRS oder HGB sein."
    End Select
End Function

' Konstante oder Formel ohne Zellbezug (z.B. =5940+24)
Private Function IstEingabe(c As Range) As Boolean
    If Not c.HasFormula Then
        IstEingabe = True
    Else
        IstEingabe = Not (c.Formula Like "*[A-Za-z]*")
    End If
End Function

Private Function IstPosition(ws As Worksheet, r As Long) As Boolean
    Dim j As Long
    If Trim$(CStr(ws.Cells(r, 2).Value)) = "" Then Exit Function
    For j = 4 To 9
        If Not IstEingabe(ws.Cells(r, j)) Then Exit Function
    Next j
    IstPosition = ws.Cells(r, 11).HasFormula Or Application.WorksheetFunction.Count(ws.Range(ws.Cells(r, 4), ws.Cells(r, 9))) > 0
End Function

Private Function IstZahl(ByVal s As String) As Boolean
    If Left$(s, 1) = "-" Then s = Mid$(s, 2)
    If s = "" Or s = "." Then Exit Function
    If s Like "*[!0-9.]*" Then Exit Function
    IstZahl = (Len(s) - Len(Replace(s, ".", ""))) <= 1
End Function

Private Function Sauber(ByVal s As String) As String
    s = Trim$(s)
    If Len(s) >= 2 And Left$(s, 1) = """" And Right$(s, 1) = """" Then s = Mid$(s, 2, Len(s) - 2)
    Sauber = Trim$(s)
End Function

Private Function AlsText(v As Variant) As String
    If IsDate(v) And VarType(v) = vbDate Then
        AlsText = Format(v, "yyyy-mm-dd")
    ElseIf VarType(v) = vbDouble Then
        AlsText = Trim$(Str$(v))
    Else
        AlsText = CStr(v)
    End If
End Function

Private Function LeseCsv() As Variant
    Dim pfad As Variant, st As Object, t As String
    pfad = Application.GetOpenFilename("CSV-Dateien (*.csv),*.csv")
    If VarType(pfad) = vbBoolean Then Exit Function
    Set st = CreateObject("ADODB.Stream")
    st.Type = 2
    st.Charset = "utf-8"
    st.Open
    st.LoadFromFile pfad
    t = st.ReadText
    st.Close
    If Len(t) > 0 Then If AscW(t) = &HFEFF Then t = Mid$(t, 2)
    t = Replace(Replace(t, vbCrLf, vbLf), vbCr, vbLf)
    If Trim$(t) = "" Then Exit Function
    LeseCsv = Split(t, vbLf)
End Function

Private Sub Schreibe(pfad As String, inhalt As String)
    Dim st As Object
    Set st = CreateObject("ADODB.Stream")
    st.Type = 2
    st.Charset = "utf-8"
    st.Open
    st.WriteText inhalt
    st.SaveToFile pfad, 2
    st.Close
End Sub
