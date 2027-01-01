Attribute VB_Name = "DCF_Wizard"
Option Explicit

' Gefuehrte Eingabe ohne eigene Eingabeblaetter: Jeder Wert steht nur dort, wo das Modell ihn liest.
Private Const INP As String = "Inputs"
Private Const START As String = "Start"
Private Const P_FIRST As Long = 60
Private Const P_LAST As Long = 79
Private Const P_COLS As Long = 23
Private Const SCHRITTE As Long = 7

Public Sub WizardKnopfAnlegen()
    Dim ws As Worksheet, s As Shape
    Set ws = ThisWorkbook.Worksheets(INP)
    ws.Unprotect
    On Error Resume Next
    ws.Shapes("btnDCFWizard").Delete
    On Error GoTo 0
    Set s = Knopf(ws, ws.Range("H5").Left, ws.Range("H5").Top, "DCF-Wizard starten", "StartWizard")
    s.Name = "btnDCFWizard"
End Sub

Public Sub StartWizard()
    Dim ws As Worksheet, n
    ' Blaetter frueherer Wizard-Versionen entfernen
    Application.DisplayAlerts = False
    On Error Resume Next
    For Each n In Array("Wizard", "Wizard_Abschluss", "Wizard_Peers", START)
        ThisWorkbook.Worksheets(n).Delete
    Next n
    ThisWorkbook.Names("wzDetail").Delete
    ThisWorkbook.Names("wzUebergang").Delete
    ThisWorkbook.Names("wzJahr").Delete
    On Error GoTo 0
    Application.DisplayAlerts = True
    Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets("Index"))
    ws.Name = START
    ActiveWindow.DisplayGridlines = False
    ws.Cells.Font.Name = "Times New Roman"
    ws.Cells.Font.Size = 11
    ws.Columns("A").ColumnWidth = 3
    ws.Columns("B").ColumnWidth = 5
    ws.Columns("C").ColumnWidth = 34
    ws.Columns("D").ColumnWidth = 14
    ws.Columns("E").ColumnWidth = 95
    ws.Columns("F").ColumnWidth = 22
    ws.Range("B2").Value = "DCF-Wizard"
    ws.Range("B2").Font.Size = 18
    ws.Range("B2").Font.Bold = True
    ws.Range("B3").Value = Uml("Eingaben direkt im Modell. Gelbe Zellen sind Pflichtfelder und noch leer. Weiter mit Tab.")
    ws.Rows(4).RowHeight = 34
    Knopf ws, ws.Range("C4").Left, ws.Range("C4").Top + 3, "Neue Firma (alles leeren)", "NeueFirma"
    Knopf ws, ws.Range("E4").Left, ws.Range("E4").Top + 3, "Weiter beim ersten offenen Schritt", "ErsterOffener"
    ws.Range("B6:F6").Value = Array("Nr.", "Schritt", "Status", "Fehlt", "")
    With ws.Range("B6:F6")
        .Interior.Color = RGB(31, 56, 100)
        .Font.Color = RGB(255, 255, 255)
        .Font.Bold = True
    End With
    Dim i As Long
    For i = 1 To SCHRITTE
        ws.Rows(6 + i).RowHeight = 46
        ws.Cells(6 + i, 2).Value = i
        ws.Cells(6 + i, 3).Value = Titel(i)
        ws.Cells(6 + i, 5).WrapText = True
        ws.Range(ws.Cells(6 + i, 2), ws.Cells(6 + i, 6)).VerticalAlignment = xlCenter
        ws.Range(ws.Cells(6 + i, 2), ws.Cells(6 + i, 6)).Borders(xlEdgeBottom).Color = RGB(200, 200, 200)
        Knopf ws, ws.Cells(6 + i, 6).Left + 4, ws.Cells(6 + i, 6).Top + 3, Uml("{Oe}ffnen"), "Oeffne" & i
    Next i
    i = 8 + SCHRITTE
    ws.Rows(i).RowHeight = 34
    Knopf(ws, ws.Cells(i, 3).Left, ws.Cells(i, 3).Top + 3, "CSV-Vorlagen und KI-Prompts", "VorlagenErzeugen").Width = 175
    Knopf ws, ws.Cells(i, 4).Left + 40, ws.Cells(i, 3).Top + 3, Uml("Abschl{ue}sse aus CSV"), "AbschlussImport"
    Knopf ws, ws.Cells(i, 5).Left + 90, ws.Cells(i, 3).Top + 3, "Peers aus CSV", "PeerImport"
    Knopf ws, ws.Cells(i, 5).Left + 270, ws.Cells(i, 3).Top + 3, "Zins laden", "ZinsLaden"
    Knopf(ws, ws.Cells(i + 2, 3).Left, ws.Cells(i + 2, 3).Top, "Abschliessen (Wizard entfernen)", "Abschliessen").Width = 190
    StatusAktualisieren
    ws.Activate
    NeuZeichnen
End Sub

Private Function Titel(i As Long) As String
    Titel = Uml(Choose(i, "Stammdaten", "Kapitalmarkt und Bewertung", "Abschl{ue}sse", "Peers", _
        "Prognose und Szenarien", "Br{ue}cke und Quellen", "Pr{ue}fen"))
End Function

Public Sub Oeffne1(): Schritt 1: End Sub
Public Sub Oeffne2(): Schritt 2: End Sub
Public Sub Oeffne3(): Schritt 3: End Sub
Public Sub Oeffne4(): Schritt 4: End Sub
Public Sub Oeffne5(): Schritt 5: End Sub
Public Sub Oeffne6(): Schritt 6: End Sub
Public Sub Oeffne7(): Schritt 7: End Sub

' ---------- Eingabezellen ----------
Private Function Eingabefelder(i As Long) As String
    Select Case i
        Case 1: Eingabefelder = "D7:D13,D15:D18,D164"
        Case 2: Eingabefelder = "D21:D31,D33:D36,D38,D41:D42,D139,D142:D144"
        Case 4: Eingabefelder = "B60:X79"
        Case 5: Eingabefelder = "D147:D148,D151:O161,D84:D90,D93:D99,D118,D123"
        Case 6: Eingabefelder = "D40,D43:D50,D53:D56,D119:D122"
    End Select
End Function

Private Function Pflicht(i As Long) As String
    Dim p As String, ws As Worksheet
    Set ws = ThisWorkbook.Worksheets(INP)
    Select Case i
        Case 1: p = "D7,D8,D9,D10,D11,D12,D15,D16,D164"
        Case 2
            p = "D22,D23,D28,D29,D33,D34,D35,D36"
            If CStr(ws.Range("D24").Value) = "Manual" Then p = p & ",D25"
            If CStr(ws.Range("D26").Value) = "Manual" Then p = p & ",D27"
            If CStr(ws.Range("D142").Value) = "Manual" Then p = p & ",D143,D144"
        Case 6: p = "D53,D54"
    End Select
    Pflicht = p
End Function

' Liefert die fehlenden Angaben eines Schritts, erste = erste offene Zelle
Private Function Fehlt(i As Long, erste As Range) As String
    Dim ws As Worksheet, c As Range, t As String, src As Worksheet
    Dim r As Long, j As Long, n As Long, k As Long, soll As Long
    Set ws = ThisWorkbook.Worksheets(INP)
    Set erste = Nothing
    If Pflicht(i) <> "" Then
        For Each c In ws.Range(Pflicht(i)).Cells
            If IsEmpty(c.Value) Then
                If erste Is Nothing Then Set erste = c
                t = t & CStr(c.Offset(0, -2).Value) & "; "
            End If
        Next c
    End If
    Select Case i
        Case 3
            Select Case UCase$(Trim$(CStr(ws.Range("D10").Value)))
                Case "IFRS": Set src = ThisWorkbook.Worksheets("Source IFRS")
                Case "HGB": Set src = ThisWorkbook.Worksheets("Source HGB")
                Case Else: Fehlt = Uml("Zuerst Rechnungslegung in Schritt 1 w{ae}hlen"): Exit Function
            End Select
            soll = Val(CStr(ws.Range("D164").Value))
            If soll < 3 Or soll > 6 Then Fehlt = "Zuerst Anzahl Ist-Jahre in Schritt 1 (3 bis 6)": Exit Function
            ' Umsatz steht in Zeile 49, Jahre rechtsbuendig in D:I
            For j = 4 To 9
                If Not IsEmpty(src.Cells(49, j).Value) Then
                    n = n + 1
                    If j < 10 - soll Then k = k + 1
                ElseIf j >= 10 - soll Then
                    If erste Is Nothing Then Set erste = src.Cells(7, j)
                End If
            Next j
            If n <> soll Or k > 0 Then
                t = "Umsatz in " & n & " Jahren, erwartet " & soll & " (rechtsb" & ChrW(252) & "ndig bis Spalte I)"
                If erste Is Nothing Then Set erste = src.Range("D7")
            End If
        Case 4
            For r = P_FIRST To P_LAST
                If Application.WorksheetFunction.CountA(ws.Range("B" & r & ":X" & r)) > 0 Then
                    If IsEmpty(ws.Cells(r, 2).Value) Or IsEmpty(ws.Cells(r, 3).Value) Or IsEmpty(ws.Cells(r, 4).Value) Then
                        t = t & "Zeile " & r & ": ID, Include oder Name; "
                        If erste Is Nothing Then Set erste = ws.Cells(r, 2)
                    Else
                        n = n + 1
                    End If
                End If
            Next r
            soll = Val(CStr(ws.Range("D102").Value))
            If n < soll Then
                t = t & n & " Peers, mindestens " & soll
                If erste Is Nothing Then Set erste = ws.Range("B" & P_FIRST)
            End If
        Case 5
            r = Val(CStr(ws.Range("D147").Value))
            j = Val(CStr(ws.Range("D148").Value))
            If r < 3 Or r > 10 Or j < 0 Or r + j < 5 Or r + j > 10 Then
                t = Uml("Detailjahre 3 bis 10, zusammen mit {Ue}bergang 5 bis 10")
                Set erste = ws.Range("D147")
            End If
    End Select
    Fehlt = t
End Function

Public Sub StatusAktualisieren()
    Dim ws As Worksheet, i As Long, t As String, erste As Range
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(START)
    On Error GoTo 0
    If ws Is Nothing Then Exit Sub
    Application.Calculate
    For i = 1 To SCHRITTE
        If i = 7 Then
            t = ThisWorkbook.Worksheets("Valuation Summary").Range("B6").Text
            ws.Cells(6 + i, 4).Value = ""
        Else
            t = Fehlt(i, erste)
            ws.Cells(6 + i, 4).Value = IIf(t = "", Uml("vollst{ae}ndig"), "offen")
            ws.Cells(6 + i, 4).Font.Color = IIf(t = "", RGB(0, 128, 0), RGB(192, 0, 0))
            ' leere Treiber sind erlaubt, das Modell nimmt dann den historischen Median
            If i = 5 And t = "" Then
                If Application.WorksheetFunction.Count(ThisWorkbook.Worksheets(INP).Range("D151:M161")) = 0 Then
                    ws.Cells(6 + i, 4).Value = "Standardwerte"
                    ws.Cells(6 + i, 4).Font.Color = RGB(197, 90, 17)
                    t = "Keine eigenen Annahmen: Das Modell nutzt die historischen Mediane."
                End If
            End If
        End If
        ws.Cells(6 + i, 5).Value = Left$(t, 250)
    Next i
End Sub

' ---------- Navigation ----------
Private Function Blatt(i As Long) As Worksheet
    Select Case i
        Case 3
            If UCase$(Trim$(CStr(ThisWorkbook.Worksheets(INP).Range("D10").Value))) = "HGB" Then
                Set Blatt = ThisWorkbook.Worksheets("Source HGB")
            Else
                Set Blatt = ThisWorkbook.Worksheets("Source IFRS")
            End If
        Case 7: Set Blatt = ThisWorkbook.Worksheets("Model Checks")
        Case Else: Set Blatt = ThisWorkbook.Worksheets(INP)
    End Select
End Function

Private Sub Schritt(i As Long)
    Dim ws As Worksheet, ziel As Range, erste As Range, c As Range, x As Double, oben As Double
    SchutzAus
    ThisWorkbook.Names.Add Name:="wzSchritt", RefersTo:="=" & i, Visible:=False
    Set ws = Blatt(i)
    ws.Activate
    If i = 7 Then
        Application.CalculateFull
        Set ziel = ws.Range("B10")
    Else
        If Fehlt(i, erste) <> "" Then Set ziel = erste
        If ziel Is Nothing Then
            If i = 3 Then Set ziel = ws.Range("I7") Else Set ziel = ws.Range(Eingabefelder(i)).Cells(1, 1)
        End If
        EingabenFreigeben ws, i
        PflichtMarkieren ws, i
    End If
    Application.GoTo ws.Cells(Application.WorksheetFunction.Max(1, ziel.Row - 6), 1), True
    ' Navigationsknoepfe in den sichtbaren Bereich legen
    x = ws.Range("F1").Left
    If ws.Name <> INP Then x = ws.Range("M1").Left
    If i = 7 Then x = ws.Range("I1").Left
    If i = 4 Then x = ws.Range("H1").Left
    oben = ws.Rows(ActiveWindow.ScrollRow).Top + 4
    If i = 4 Then oben = ws.Rows(P_FIRST - 3).Top
    Knopf(ws, x, oben, Uml("Zur{ue}ck"), "Zurueck").Name = "wzZurueck"
    Knopf(ws, x + 134, oben, IIf(i = SCHRITTE, Uml("Zur {Ue}bersicht"), "Weiter"), "Weiter").Name = "wzWeiter"
    Knopf(ws, x + 268, oben, Uml("{Ue}bersicht"), "Uebersicht").Name = "wzStart"
    ziel.Select
    If i < 7 Then
        ws.Protect DrawingObjects:=False, Contents:=True, UserInterfaceOnly:=True
        ws.EnableSelection = xlUnlockedCells
    End If
End Sub

Private Sub EingabenFreigeben(ws As Worksheet, i As Long)
    Dim c As Range
    ws.Cells.Locked = True
    If i = 3 Then
        For Each c In ws.Range("D7:I128").Cells
            If IstEingabe(c) And Trim$(CStr(ws.Cells(c.Row, 2).Value)) <> "" And IstPosition(ws, c.Row) Then c.Locked = False
        Next c
        ws.Range("D5").Locked = False
    Else
        For Each c In ws.Range(Eingabefelder(i)).Cells
            If IstEingabe(c) Then c.MergeArea.Locked = False
        Next c
    End If
End Sub

' Gelb = Pflichtfeld leer; die urspruengliche Fuellfarbe kommt beim Verlassen zurueck
Private Sub PflichtMarkieren(ws As Worksheet, i As Long)
    Dim c As Range
    If Pflicht(i) = "" Then Exit Sub
    For Each c In ws.Range(Pflicht(i)).Cells
        If IsEmpty(c.Value) Then c.Interior.Color = RGB(255, 255, 0)
    Next c
End Sub

Private Sub SchutzAus()
    Dim n, c As Range, ws As Worksheet, k
    For Each n In Array(INP, "Source IFRS", "Source HGB", "Model Checks")
        Set ws = ThisWorkbook.Worksheets(n)
        ws.Unprotect
        ws.EnableSelection = xlNoRestrictions
        On Error Resume Next
        ws.Shapes("wzZurueck").Delete
        ws.Shapes("wzWeiter").Delete
        ws.Shapes("wzStart").Delete
        On Error GoTo 0
    Next n
    For Each k In Array(1, 2, 6)
        For Each c In ThisWorkbook.Worksheets(INP).Range(Pflicht(CLng(k)) & ",D25,D27,D143,D144").Cells
            If c.Interior.Color = RGB(255, 255, 0) And Not IsEmpty(c.Value) Then c.Interior.Color = RGB(238, 243, 251)
        Next c
    Next k
End Sub

Private Function Aktuell() As Long
    On Error Resume Next
    Aktuell = Val(Mid$(ThisWorkbook.Names("wzSchritt").RefersTo, 2))
    On Error GoTo 0
    If Aktuell < 1 Or Aktuell > SCHRITTE Then Aktuell = 1
End Function

Public Sub Weiter()
    Dim i As Long, t As String, erste As Range
    i = Aktuell()
    If i = SCHRITTE Then Uebersicht: Exit Sub
    Application.Calculate
    t = Fehlt(i, erste)
    If t <> "" Then
        If MsgBox("Noch offen: " & Left$(t, 600) & vbCrLf & vbCrLf & "Trotzdem weiter?", vbYesNo + vbDefaultButton2 + vbExclamation) <> vbYes Then
            If Not erste Is Nothing Then Schritt i
            Exit Sub
        End If
    End If
    If i = 5 Then HorizontAnpassen
    Schritt i + 1
End Sub

Public Sub Zurueck()
    If Aktuell() = 1 Then Uebersicht Else Schritt Aktuell() - 1
End Sub

Public Sub Uebersicht()
    SchutzAus
    StatusAktualisieren
    ThisWorkbook.Worksheets(START).Activate
    NeuZeichnen
End Sub

' Excel zeichnet Formen nach Blattwechseln per Makro manchmal nicht neu
Private Sub NeuZeichnen()
    Application.ScreenUpdating = True
    DoEvents
    ActiveWindow.SmallScroll Down:=1
    ActiveWindow.SmallScroll Up:=1
End Sub

Public Sub ErsterOffener()
    Dim i As Long, erste As Range
    For i = 1 To 6
        If Fehlt(i, erste) <> "" Then Schritt i: Exit Sub
    Next i
    Schritt 7
End Sub

' ---------- Abschluss vor der Abgabe ----------
Public Sub Abschliessen()
    Dim t As String, c As Range, k
    Application.CalculateFull
    t = Uml("Startseite und Wizard-Kn{oe}pfe entfernen? Deine Eingaben bleiben erhalten.")
    If ThisWorkbook.Worksheets("Model Checks").Range("G9").Text Like "PASS*" = False Then
        t = Uml("Achtung: Die Model Checks sind noch nicht bestanden.") & vbCrLf & vbCrLf & t
    End If
    If MsgBox(t, vbYesNo + vbDefaultButton2 + vbQuestion) <> vbYes Then Exit Sub
    SchutzAus
    ' gelbe Markierung auch bei leeren Feldern zuruecknehmen
    For Each k In Array(1, 2, 6)
        For Each c In ThisWorkbook.Worksheets(INP).Range(Pflicht(CLng(k)) & ",D25,D27,D143,D144").Cells
            If c.Interior.Color = RGB(255, 255, 0) Then c.Interior.Color = RGB(238, 243, 251)
        Next c
    Next k
    ThisWorkbook.Worksheets("Valuation Summary").Activate
    Application.DisplayAlerts = False
    On Error Resume Next
    ThisWorkbook.Worksheets(INP).Shapes("btnDCFWizard").Delete
    ThisWorkbook.Names("wzSchritt").Delete
    ThisWorkbook.Worksheets(START).Delete
    On Error GoTo 0
    Application.DisplayAlerts = True
    MsgBox "Wizard entfernt. Neu starten mit Alt+F8, StartWizard."
End Sub

' ---------- Neue Firma ----------
Public Sub NeueFirma()
    Dim ws As Worksheet, n As Long, fehler As String
    If MsgBox(Uml("ALLE firmenbezogenen Eingaben, Notizen, Kommentare, Peers, Abschl{ue}sse und Quellenangaben werden gel{oe}scht. " & _
        "Das l{ae}sst sich nicht r{ue}ckg{ae}ngig machen. Vorher unter neuem Namen speichern. Jetzt leeren?"), _
        vbYesNo + vbDefaultButton2 + vbCritical) <> vbYes Then Exit Sub
    SchutzAus
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual
    On Error GoTo abbruch

    Set ws = ThisWorkbook.Worksheets(INP)
    Leeren ws.Range("D7:D13,D15:D18,D21:D23,D25,D27,D33:D36,D38,D41:D42,D46:D48,D53:D56"), n, fehler
    Leeren ws.Range("E22,E23,E26,E123,D123,D143:D144,D164"), n, fehler
    Leeren ws.Range("B60:X79,D84:D90,D93:D99,D151:O161"), n, fehler
    ws.Range("D147").Value = 5
    ws.Range("D148").Value = 0

    NurZahlenLeeren ThisWorkbook.Worksheets("Source IFRS").Range("D7:I128"), n, fehler
    NurZahlenLeeren ThisWorkbook.Worksheets("Source HGB").Range("D7:I128"), n, fehler
    Leeren ThisWorkbook.Worksheets("Peer Data").Range("AC9:AC28"), n, fehler
    Leeren ThisWorkbook.Worksheets("Non-Operating Assets").Range("B9:J21"), n, fehler
    Leeren ThisWorkbook.Worksheets("Data Sources").Range("B5:D19"), n, fehler
    ' Pruefvermerke gehoeren zur alten Firma
    On Error Resume Next
    ThisWorkbook.Names("Review_Ack").RefersToRange.ClearContents
    On Error GoTo abbruch
    Leeren ThisWorkbook.Worksheets("Model Checks").Range("B149:H149"), n, fehler
    ' manuell eingetragene Kursreihen
    Set ws = ThisWorkbook.Worksheets("Raw Market Data")
    Leeren ws.Range("B10:V142"), n, fehler
    ws.Range("B8:V8").Value = "Stock History"

    KommentareLoeschen
    ThisWorkbook.Worksheets("Valuation Summary").Range("C5").Value = "Base"

    Application.Calculation = xlCalculationAutomatic
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    HorizontAnpassen
    LetztesJahrFragen
    Uebersicht
    If fehler = "" Then
        MsgBox n & Uml(" Zellen geleert. Fehlerwerte im Modell sind normal, bis die neuen Daten eingegeben sind.")
    Else
        MsgBox n & " Zellen geleert. NICHT geleert:" & vbCrLf & Left$(fehler, 700)
    End If
    Exit Sub
abbruch:
    Application.Calculation = xlCalculationAutomatic
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    MsgBox "Abbruch beim Leeren: " & Err.Description & ". Datei ohne Speichern schliessen."
End Sub

' Die Jahresspalten D:I enden mit dem letzten Ist-Jahr, D5 ist das erste
Private Sub LetztesJahrFragen()
    Dim t As String
    t = Trim$(InputBox("Letztes Ist-Jahr der neuen Firma (JJJJ):", "Neue Firma", CStr(Year(Date) - 1)))
    If Not t Like "####" Then Exit Sub
    ThisWorkbook.Worksheets("Source IFRS").Range("D5").Value = Val(t) - 5
    ThisWorkbook.Worksheets("Source HGB").Range("D5").Value = Val(t) - 5
End Sub

' Zelle fuer Zelle: leere Zellen stoeren nicht, Formeln mit Bezug bleiben stehen
Private Sub Leeren(rg As Range, n As Long, fehler As String)
    Dim c As Range
    For Each c In rg.Cells
        If Not IsEmpty(c.Value) Or c.HasFormula Then
            If IstEingabe(c) Then
                On Error Resume Next
                c.MergeArea.ClearContents
                If Err.Number = 0 Then n = n + 1 Else fehler = fehler & c.Parent.Name & "!" & c.Address(False, False) & vbCrLf
                Err.Clear
                On Error GoTo 0
            End If
        End If
    Next c
End Sub

' Abschluesse: nur Zahlen, damit Beschriftungen stehen bleiben
Private Sub NurZahlenLeeren(rg As Range, n As Long, fehler As String)
    Dim c As Range
    For Each c In rg.Cells
        If IstEingabe(c) And Not IsEmpty(c.Value) Then
            If c.HasFormula Or VarType(c.Value2) = vbDouble Then Leeren c, n, fehler
        End If
    Next c
End Sub

Private Sub KommentareLoeschen()
    Dim ws As Worksheet, i As Long
    For Each ws In ThisWorkbook.Worksheets
        ws.Unprotect
        On Error Resume Next
        For i = ws.Comments.Count To 1 Step -1
            ws.Comments(i).Delete
        Next i
        For i = ws.CommentsThreaded.Count To 1 Step -1
            ws.CommentsThreaded(i).Delete
        Next i
        On Error GoTo 0
    Next ws
End Sub

Private Function Knopf(ws As Worksheet, x As Double, y As Double, titelText As String, makro As String) As Shape
    Dim s As Shape
    Set s = ws.Shapes.AddShape(5, x, y, 128, 28)
    s.Fill.ForeColor.RGB = RGB(197, 90, 17)
    s.Line.Visible = False
    s.Placement = xlFreeFloating
    With s.TextFrame2.TextRange
        .Text = titelText
        .Font.Size = 10
        .Font.Fill.ForeColor.RGB = RGB(255, 255, 255)
        .ParagraphFormat.Alignment = 2
    End With
    s.TextFrame2.VerticalAnchor = 3
    s.OnAction = makro
    Set Knopf = s
End Function

' Umlaute, weil die .bas-Datei nur ASCII enthaelt
Private Function Uml(ByVal s As String) As String
    s = Replace(s, "{ae}", ChrW(228))
    s = Replace(s, "{oe}", ChrW(246))
    s = Replace(s, "{ue}", ChrW(252))
    s = Replace(s, "{Ue}", ChrW(220))
    s = Replace(s, "{Oe}", ChrW(214))
    s = Replace(s, "{Ae}", ChrW(196))
    s = Replace(s, "{ss}", ChrW(223))
    Uml = s
End Function

' ---------- 2: Vorlagen und Prompts ----------
Public Sub VorlagenErzeugen()
    Dim ordner As String, ws As Worksheet, jahr As String, j As Long, r As Long, k As Long
    Dim csv As String, p As String, kopf As String
    ordner = Environ$("TEMP") & "\"
    jahr = Trim$(InputBox("Letztes Ist-Jahr (JJJJ):", "CSV-Vorlagen", CStr(Year(Date) - 1)))
    If jahr = "" Then Exit Sub
    If Not jahr Like "####" Then MsgBox "Geschaeftsjahr als JJJJ.": Exit Sub
    ' ohne Angabe in Inputs D10 gilt IFRS
    If UCase$(Trim$(CStr(ThisWorkbook.Worksheets(INP).Range("D10").Value))) = "HGB" Then
        Set ws = ThisWorkbook.Worksheets("Source HGB")
    Else
        Set ws = ThisWorkbook.Worksheets("Source IFRS")
    End If

    csv = "Zeile;Position"
    For j = 5 To 0 Step -1
        csv = csv & ";" & (Val(jahr) - j)
    Next j
    kopf = csv
    For r = 7 To 128
        If IstPosition(ws, r) Then
            csv = csv & vbCrLf & r & ";" & Replace(CStr(ws.Cells(r, 2).Value), ";", ",") & String$(6, ";")
        End If
    Next r

    Dim norm As String
    norm = Trim$(ThisWorkbook.Worksheets(INP).Range("D10").Value & " " & ThisWorkbook.Worksheets(INP).Range("D11").Value)
    If norm = "" Then norm = "Konzernabschluss (nicht Einzelabschluss)"
    p = ""
    p = p & Uml("Erstelle aus den beigef{ue}gten Jahresabschl{ue}ssen eine CSV-Datei mit den Posten unten.") & vbCrLf
    p = p & Uml("Regeln:") & vbCrLf
    p = p & Uml("- Zeilen, Zeilennummern, Postennamen, Reihenfolge und Kopfzeile unver{ae}ndert lassen. Trennzeichen ;") & vbCrLf
    p = p & Uml("- ") & norm & Uml(". Alle Werte in Millionen der Berichtsw{ae}hrung.") & vbCrLf
    p = p & Uml("- Dezimalpunkt, keine Tausendertrennzeichen, keine W{ae}hrungszeichen.") & vbCrLf
    p = p & Uml("- Aufwendungen und Ertragsteuern negativ, Bilanzposten positiv.") & vbCrLf
    p = p & Uml("- Je Jahr den zuletzt ver{oe}ffentlichten (angepassten) Wert verwenden.") & vbCrLf
    p = p & Uml("- Nicht ausgewiesen oder Jahr nicht vorhanden: Feld leer. Nichts sch{ae}tzen, berechnen oder umgliedern, ohne es zu nennen.") & vbCrLf
    p = p & Uml("- Pr{ue}fe je Jahr: Aktiva = Eigenkapital + Schulden. Abweichungen melden.") & vbCrLf
    p = p & Uml("- Finanzschulden: alle Finanzschulden inkl. gegen{ue}ber Nahestehenden, ohne Leasing. Leasingverbindlichkeiten nur in den Leasing-Zeilen.") & vbCrLf
    p = p & Uml("- Posten mit (within row ...) sind Davon-Werte der genannten Zeile, nicht zus{ae}tzlich addieren.") & vbCrLf
    p = p & Uml("- Bei (enter 0 if none) 0 eintragen, wenn es den Posten nachweislich nicht gibt.") & vbCrLf
    p = p & Uml("- Ausgabe: zuerst nur die CSV in einem Codeblock, danach Quellenliste (Zeile, Jahr, Bericht, Seite) und offene Punkte.") & vbCrLf
    p = p & vbCrLf & csv
    Schreibe ordner & "Prompt_Abschluss.txt", p

    kopf = ""
    For k = 2 To 24
        kopf = kopf & IIf(k > 2, ";", "") & ThisWorkbook.Worksheets(INP).Cells(59, k).Value
    Next k

    p = ""
    p = p & Uml("Erstelle eine CSV-Datei mit Daten der Vergleichsunternehmen.") & vbCrLf
    p = p & Uml("Peers: [HIER EINTRAGEN]") & vbCrLf
    p = p & Uml("Bewertungsstichtag: [JJJJ-MM-TT]") & vbCrLf
    p = p & Uml("Quellen: zuerst beigef{ue}gte Berichte. Fehlt etwas, recherchiere selbst {ue}ber verf{ue}gbare Finanzdaten-Konnektoren (z.B. Bigdata.com) oder offizielle Investor-Relations-Seiten.") & vbCrLf
    p = p & Uml("Nur die genannten Peers, keine erg{ae}nzen oder streichen. Nur bis zum Stichtag Ver{oe}ffentlichtes, Marktkapitalisierung zum Stichtag.") & vbCrLf
    p = p & Uml("Jeder Wert braucht eine Quelle (Dokument und Seite, URL oder Konnektor). Nichts aus dem Ged{ae}chtnis.") & vbCrLf
    p = p & Uml("Regeln:") & vbCrLf
    p = p & Uml("- Eine Zeile je Unternehmen, h{oe}chstens 20. Kopfzeile unver{ae}ndert. Trennzeichen ; und kein ; in Feldern.") & vbCrLf
    p = p & Uml("- Betr{ae}ge in Millionen der Berichtsw{ae}hrung des Peers, Aktienzahl in Millionen. Dezimalpunkt, keine Tausendertrennzeichen. Datum JJJJ-MM-TT.") & vbCrLf
    p = p & Uml("- Peer ID: B{oe}rse:Ticker, z.B. XPAR:OR. Include: leer lassen, das entscheide ich. Company: Name. Currency: ISO-Code.") & vbCrLf
    p = p & Uml("- Shares (m) nur, wenn Market cap override leer ist. Market cap override immer mit Market cap override date und Quelle.") & vbCrLf
    p = p & Uml("- Period end: Ende der LTM-Periode. Publication date: Ver{oe}ffentlichung dieses Berichts.") & vbCrLf
    p = p & Uml("- Financial debt: alle Finanzschulden inkl. Leasingverbindlichkeiten (passend zu EBITDA nach IFRS 16), bei allen Peers gleich. Cash: Zahlungsmittel und kurzfristige Wertpapiere.") & vbCrLf
    p = p & Uml("- Minority interests, Non-op assets, Preferred claims: aus der Bilanz, 0 wenn nachweislich keine.") & vbCrLf
    p = p & Uml("- LTM revenue, EBITDA, EBIT, net income (Anteil Mutter): letzte zw{oe}lf Monate, berichtet, nicht bereinigt.") & vbCrLf
    p = p & Uml("- Tax rate als Dezimalzahl (0.25). Comparability rationale: nur Gesch{ae}ftsfelder und Regionen beschreiben, nicht bewerten. Source: URL. Retrieved date: heute.") & vbCrLf
    p = p & Uml("- Non-op assets verified: leer lassen, pr{ue}fe ich selbst.") & vbCrLf
    p = p & Uml("- Unbekannt: Feld leer, nichts sch{ae}tzen.") & vbCrLf
    p = p & Uml("- Ausgabe: zuerst nur die CSV in einem Codeblock, danach Quellenliste und offene Punkte.") & vbCrLf
    p = p & vbCrLf & kopf
    Schreibe ordner & "Prompt_Peers.txt", p
    ' Prompts direkt zum Kopieren oeffnen
    Shell "notepad.exe """ & ordner & "Prompt_Peers.txt""", vbNormalFocus
    Shell "notepad.exe """ & ordner & "Prompt_Abschluss.txt""", vbNormalFocus
    MsgBox Uml("Zwei Prompts sind im Editor ge{oe}ffnet. Im Peer-Prompt Peers und Stichtag eintragen. Strg+A, Strg+C, mit den Berichten in die KI einf{ue}gen. Antwort als CSV (UTF-8) speichern und {ue}ber den CSV-Knopf importieren.")
End Sub

' ---------- 3: Abschluesse ----------
Public Sub AbschlussImport()
    SchutzAus
    Dim z, f, ws As Worksheet, i As Long, j As Long, r As Long, n As Long, s As String
    z = LeseCsv()
    If IsEmpty(z) Then Exit Sub
    Set ws = Quellblatt()
    If ws Is Nothing Then Exit Sub
    f = Split(z(0), ";")
    If UBound(f) <> 7 Or Sauber(f(0)) <> "Zeile" Then MsgBox "Falsche Kopfzeile.": Exit Sub
    For j = 2 To 7
        If Val(Sauber(f(j))) <> Val(Sauber(f(2))) + j - 2 Then MsgBox "Jahre muessen fortlaufend sein.": Exit Sub
    Next j
    ' erst alles pruefen, dann schreiben
    For i = 1 To UBound(z)
        If Trim$(z(i)) <> "" Then
            f = Split(z(i), ";")
            If UBound(f) <> 7 Then MsgBox "CSV-Zeile " & (i + 1) & ": 8 Felder erwartet.": Exit Sub
            r = Val(Sauber(f(0)))
            If r < 7 Or r > 128 Then MsgBox "CSV-Zeile " & (i + 1) & ": ungueltige Zeilennummer.": Exit Sub
            If Not IstPosition(ws, r) Or Sauber(f(1)) <> Trim$(Replace(CStr(ws.Cells(r, 2).Value), ";", ",")) Then
                MsgBox "CSV-Zeile " & (i + 1) & ": Position passt nicht zu Blattzeile " & r & ".": Exit Sub
            End If
            For j = 2 To 7
                s = Sauber(f(j))
                If s <> "" And Not IstZahl(s) Then MsgBox "CSV-Zeile " & (i + 1) & ": keine Zahl: " & s: Exit Sub
            Next j
        End If
    Next i
    If MsgBox("Alle Werte in '" & ws.Name & "' werden ersetzt. Fortfahren?", vbYesNo + vbExclamation) <> vbYes Then Exit Sub
    For r = 7 To 128
        If IstPosition(ws, r) Then
            For j = 4 To 9
                If IstEingabe(ws.Cells(r, j)) Then ws.Cells(r, j).ClearContents
            Next j
        End If
    Next r
    f = Split(z(0), ";")
    ws.Range("D5").Value = Val(Sauber(f(2)))
    For i = 1 To UBound(z)
        If Trim$(z(i)) <> "" Then
            f = Split(z(i), ";")
            r = Val(Sauber(f(0)))
            For j = 2 To 7
                s = Sauber(f(j))
                If s <> "" And IstEingabe(ws.Cells(r, j + 2)) Then ws.Cells(r, j + 2).Value = Val(s): n = n + 1
            Next j
        End If
    Next i
    Application.Calculate
    StatusAktualisieren
    MsgBox n & " Werte importiert. Stichproben gegen die Berichte pruefen."
End Sub

' ---------- 4: Peers ----------
Public Sub PeerImport()
    SchutzAus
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
    StatusAktualisieren
    MsgBox n & " Peers importiert."
End Sub

' ---------- Zins ----------
Public Sub ZinsLaden()
    Select Case UCase$(Left$(ThisWorkbook.Worksheets(INP).Range("D9").Value, 3))
        Case "EUR": RiskFreeLaden
        Case "USD": USTreasury_Laden
        Case Else: MsgBox "Nur EUR und USD automatisch. Zins in Inputs D19 eintragen.": Exit Sub
    End Select
    Application.Calculate
    StatusAktualisieren
    MsgBox "Stand Inputs D20: " & Format(ThisWorkbook.Worksheets(INP).Range("D20").Value, "0.00%")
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
    IstPosition = r = 43 Or ws.Cells(r, 11).HasFormula Or Application.WorksheetFunction.Count(ws.Range(ws.Cells(r, 4), ws.Cells(r, 9))) > 0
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
    ' Codeblock-Markierungen und Leerzeilen aus der KI-Antwort entfernen
    Dim zeile, rein As String
    For Each zeile In Split(t, vbLf)
        If Trim$(zeile) <> "" And Left$(Trim$(zeile), 3) <> "```" Then rein = rein & IIf(rein = "", "", vbLf) & Trim$(zeile)
    Next zeile
    If rein = "" Then Exit Function
    LeseCsv = Split(rein, vbLf)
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

' ---------- Prognosezeitraum ein- und ausklappen ----------
Public Sub HorizontAnpassen()
    Dim cfg, y As Range, ws As Worksheet, n As Long, i As Long
    Application.Calculate
    n = Val(ThisWorkbook.Names("Yr_Total").RefersToRange.Value)
    If n < 5 Or n > 10 Then Exit Sub
    For Each cfg In Array(Array("Assumptions", "J"), Array("Operating Model", "J"), _
                          Array("Working Capital", "J"), Array("DCF Valuation", "D"), _
                          Array("Sens_Engine", "F"), Array("Sens_Engine", "Q"))
        Set ws = ThisWorkbook.Worksheets(cfg(0))
        Set y = ws.Columns(cfg(1)).Resize(, 10)
        For i = 1 To 10
            Do While y.Columns(i).OutlineLevel > 1
                y.Columns(i).Ungroup
            Loop
        Next i
        y.Hidden = False
        If n < 10 Then
            With ws.Columns(cfg(1)).Offset(0, n).Resize(, 10 - n)
                .Group
                .Hidden = True
            End With
        End If
    Next cfg
End Sub
