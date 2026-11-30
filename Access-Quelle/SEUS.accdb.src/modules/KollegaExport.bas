Attribute VB_Name = "KollegaExport"
Option Compare Database
Option Explicit

' Export nach Kollega als eine JSON-Datei (UTF-8 ohne BOM).
'
' Zeitraum: die letzten 7 Jahre (nach Belegdatum). Abschnitte der Datei:
'   rechnungen (mit positionen), eingangsrechnungen, zahlungseingaenge, zahlungsausgaenge,
'   zuordnungenZahlungseingaenge (T_Rechnungen_ZE), zuordnungenZahlungsausgaenge (T_EingangsRechnungen_ZA),
'   buchungen, leistungen, projekte, kartei (mit ansprechpartner, adressen, flags, aktivitaet),
'   Stammdaten: mitarbeiter, produkte, produktgruppen, zahlungsarten, ausgabenarten, buchungsarten,
'   ustRegelungen, ustSaetze, sprachen, status.
'
' Kartei: Einträge, denen im Zeitraum etwas zugeordnet war (Ausgangs-/Eingangsrechnungen,
' Zahlungseingänge/-ausgänge, Leistungen, Lieferscheine, Buchungen, Verrechnungen),
' Einträge mit Text im Memo (Feld Anmerkungen) und jeder Eintrag, auf den ein exportierter
' Datensatz verweist.
'
' Damit Zuordnungen vollständig sind, kommen auch ältere Rechnungen und Zahlungen mit,
' wenn sie einer Zahlung bzw. Rechnung aus dem Zeitraum zugeordnet sind.
'
' Alle Datensätze behalten ihre SEUS-IDs, Verweise (KarteiID, RechnungID, ZEID ...) bleiben gültig.
' Felder, deren Name nach Passwort aussieht, werden nicht exportiert.
'
' Geschwindigkeit: Server-Tabellen (T_Leistungen, T_Projekte, T_Mitarbeiter, T_Status) werden
' nur allein abgefragt, nie mit lokalen Tabellen verknüpft; der Rest läuft über Dictionaries.

Private Const JAHRE As Integer = 7

Private mSt As Object          ' ADODB.Stream für die Ausgabe
Private mAbschnitt As String   ' aktueller Abschnitt
Private mZaehler As Long       ' Datensätze im aktuellen Abschnitt
Private mAnzahl As Object      ' Abschnitt -> Anzahl Datensätze (für die Meldung)

' Startpunkt für den Knopf im Menü
Public Sub KollegaExportStarten()
    Dim Datei As String, Art As Variant, T As String

    Datei = CurrentProject.Path & "\Kollega_Export_" & Format(Date, "yyyy-mm-dd") & ".json"
    Datei = InputBox("Rechnungen, Zahlungen, Leistungen und Kartei der letzten " & JAHRE & _
                     " Jahre (dazu Karteieinträge mit Memo) werden als JSON-Datei für Kollega gespeichert." & _
                     vbCrLf & vbCrLf & "Datei:", "Export nach Kollega", Datei)
    If Datei = "" Then Exit Sub

    On Error GoTo Fehler
    If Dir(Datei) <> "" Then
        If MsgBox("Die Datei gibt es schon. Überschreiben?", vbYesNo + vbQuestion, "Export nach Kollega") <> vbYes Then Exit Sub
    End If

    DoCmd.Hourglass True
    ExportiereAlles Datei
    DoCmd.Hourglass False
    For Each Art In mAnzahl.Keys
        T = T & "  " & Art & ": " & mAnzahl(Art) & vbCrLf
    Next Art
    MsgBox "Export fertig:" & vbCrLf & Datei & vbCrLf & vbCrLf & T, vbInformation, "Export nach Kollega"
    Exit Sub

Fehler:
    Dim Meldung As String
    Meldung = Err.Description
    DoCmd.Hourglass False
    On Error Resume Next
    If Not mSt Is Nothing Then mSt.Close
    Set mSt = Nothing
    MsgBox "Export abgebrochen." & vbCrLf & vbCrLf & "Fehler: " & Meldung & _
           IIf(mAbschnitt <> "", vbCrLf & "Bei: " & mAbschnitt, ""), vbCritical, "Export nach Kollega"
End Sub

' Schreibt die ganze Exportdatei
Public Sub ExportiereAlles(Datei As String)
    Dim Grenze As Date, G As String
    Dim Akt As Object, R As Object, ER As Object, ZE As Object, ZA As Object, P As Object
    Dim RZE As Object, ERZA As Object, Pos As Object
    Dim rs As DAO.Recordset, ID As Long

    Grenze = DateAdd("yyyy", -JAHRE, Date)
    G = Format(Grenze, "\#mm\/dd\/yyyy\#")
    Set mAnzahl = CreateObject("Scripting.Dictionary")
    mAbschnitt = ""

    ' --- 1. Welche Belege kommen mit?
    Set R = IdMenge("SELECT ID FROM T_Rechnungen WHERE Datum >= " & G)
    Set ER = IdMenge("SELECT ID FROM T_EingangsRechnungen WHERE Datum >= " & G)
    Set ZE = IdMenge("SELECT ID FROM [T_Zahlungseingänge] WHERE Datum >= " & G)
    Set ZA = IdMenge("SELECT ID FROM [T_Zahlungsausgänge] WHERE Datum >= " & G)

    ' Zuordnungen, bei denen eine Seite im Zeitraum liegt; die andere Seite kommt dann auch mit
    Set RZE = Zuordnungen("SELECT ID, RechnungID, ZEID FROM T_Rechnungen_ZE", R, ZE)
    Set ERZA = Zuordnungen("SELECT ID, ERID, ZAID FROM T_EingangsRechnungen_ZA", ER, ZA)

    ' Alte Direktzuordnung Rechnung -> Zahlungseingang
    Set rs = Lies("SELECT ID, ZahlungseingangID FROM T_Rechnungen WHERE ZahlungseingangID Is Not Null")
    Do While Not rs.EOF
        If R.Exists(CLng(rs!ID)) Then Merke ZE, rs!ZahlungseingangID.Value
        rs.MoveNext
    Loop
    rs.Close

    ' --- 2. Kartei: Aktivität im Zeitraum und Memo
    Set Akt = CreateObject("Scripting.Dictionary")
    Aktivitaet Akt, "Rechnungen", "T_Rechnungen", "KarteiID", "Datum", G
    Aktivitaet Akt, "Eingangsrechnungen", "T_EingangsRechnungen", "LiefKarteiID", "Datum", G
    Aktivitaet Akt, "Zahlungseingänge", "[T_Zahlungseingänge]", "KarteiID", "Datum", G
    Aktivitaet Akt, "Zahlungsausgänge", "[T_Zahlungsausgänge]", "KarteiID", "Datum", G
    Aktivitaet Akt, "Leistungen", "T_Leistungen", "KarteiID", "Datum", G
    Aktivitaet Akt, "Lieferscheine", "T_Lieferscheine", "KarteiID", "Datum", G
    Aktivitaet Akt, "Buchungen", "T_Buchungen", "KarteiID", "Datum", G
    Aktivitaet Akt, "Verrechnungen", "T_VerrechnungKunden", "KarteiID", "DatumBis", G
    MemoEintraege Akt
    Set P = CreateObject("Scripting.Dictionary")

    ' --- 3. Datei schreiben
    Set mSt = CreateObject("ADODB.Stream")
    mSt.Type = 2                ' Text
    mSt.Charset = "utf-8"
    mSt.Open
    mSt.WriteText "{""quelle"":""SEUS"",""exportiertAm"":" & J(Now) & ",""zeitraumAb"":" & J(Grenze)

    ' Ausgangsrechnungen mit Positionen
    Set Pos = CreateObject("Scripting.Dictionary")
    Set rs = Lies("SELECT * FROM T_RechnungsPos WHERE RechnungID Is Not Null ORDER BY RechnungID, Pos, ID")
    Do While Not rs.EOF
        ID = rs!RechnungID
        If R.Exists(ID) Then Anhaengen Pos, ID, "{" & Felder(rs) & "}"
        rs.MoveNext
    Loop
    rs.Close
    AbschnittStart "rechnungen"
    Set rs = Lies("SELECT * FROM T_Rechnungen ORDER BY Datum, Nr")
    Do While Not rs.EOF
        ID = rs!ID
        If R.Exists(ID) Then
            KarteiDazu Akt, rs!KarteiID.Value
            Zeile "{" & Felder(rs) & ",""positionen"":[" & Wert(Pos, ID) & "]}"
        End If
        rs.MoveNext
    Loop
    rs.Close
    AbschnittEnde
    Set Pos = Nothing

    ' Eingangsrechnungen, Zahlungen
    BelegAbschnitt "eingangsrechnungen", "SELECT * FROM T_EingangsRechnungen ORDER BY Datum, ID", ER, "LiefKarteiID", Akt
    BelegAbschnitt "zahlungseingaenge", "SELECT * FROM [T_Zahlungseingänge] ORDER BY Datum, ID", ZE, "KarteiID", Akt
    BelegAbschnitt "zahlungsausgaenge", "SELECT * FROM [T_Zahlungsausgänge] ORDER BY Datum, ID", ZA, "KarteiID", Akt

    ' Zuordnungen Zahlung <-> Rechnung
    BelegAbschnitt "zuordnungenZahlungseingaenge", "SELECT * FROM T_Rechnungen_ZE ORDER BY ID", RZE, "", Akt
    BelegAbschnitt "zuordnungenZahlungsausgaenge", "SELECT * FROM T_EingangsRechnungen_ZA ORDER BY ID", ERZA, "", Akt

    ' Buchungen im Zeitraum
    AbschnittStart "buchungen"
    Set rs = Lies("SELECT * FROM T_Buchungen WHERE Datum >= " & G & " ORDER BY Datum, ID")
    Do While Not rs.EOF
        KarteiDazu Akt, rs!KarteiID.Value
        Zeile "{" & Felder(rs) & "}"
        rs.MoveNext
    Loop
    rs.Close
    AbschnittEnde

    ' Leistungen im Zeitraum (Server-Tabelle, nur nach Datum gefiltert)
    AbschnittStart "leistungen"
    Set rs = Lies("SELECT * FROM T_Leistungen WHERE Datum >= " & G & " ORDER BY Datum, ID")
    Do While Not rs.EOF
        KarteiDazu Akt, rs!KarteiID.Value
        Merke P, rs!ProjektID.Value
        Zeile "{" & Felder(rs) & "}"
        rs.MoveNext
    Loop
    rs.Close
    AbschnittEnde

    ' Projekte: der exportierten Karteieinträge und der exportierten Leistungen
    AbschnittStart "projekte"
    Set rs = Lies("SELECT * FROM T_Projekte ORDER BY ID")
    Do While Not rs.EOF
        If P.Exists(CLng(rs!ID)) Or Akt.Exists(CLng(Nz(rs!KarteiID, 0))) Then
            KarteiDazu Akt, rs!KarteiID.Value
            Zeile "{" & Felder(rs) & "}"
        End If
        rs.MoveNext
    Loop
    rs.Close
    AbschnittEnde

    ' Kartei (nach den Belegen, damit alle Verweise enthalten sind)
    KarteiAbschnitt Akt

    ' Stammdaten (vollständig)
    GanzeTabelle "mitarbeiter", "SELECT * FROM T_Mitarbeiter ORDER BY ID"
    GanzeTabelle "produkte", "SELECT * FROM T_Produkte ORDER BY ID"
    GanzeTabelle "produktgruppen", "SELECT * FROM T_Produktgruppen ORDER BY ID"
    GanzeTabelle "zahlungsarten", "SELECT * FROM T_Zahlungsarten ORDER BY ID"
    GanzeTabelle "ausgabenarten", "SELECT * FROM T_AusgabenArten ORDER BY ID"
    GanzeTabelle "buchungsarten", "SELECT * FROM T_Buchungsarten ORDER BY ID"
    GanzeTabelle "ustRegelungen", "SELECT * FROM T_UstRegelungen ORDER BY ID"
    GanzeTabelle "ustSaetze", "SELECT * FROM [T_UstSätze] ORDER BY ID"
    GanzeTabelle "sprachen", "SELECT * FROM T_Sprachen ORDER BY ID"
    GanzeTabelle "status", "SELECT * FROM T_Status ORDER BY ID"

    mAbschnitt = ""
    mSt.WriteText vbCrLf & "}" & vbCrLf
    SpeichereOhneBom Datei
End Sub

' --- Abschnitte

' Belegtabelle, gefiltert auf die ID-Menge; KarteiFeld leer = kein Karteiverweis
Private Sub BelegAbschnitt(Name As String, Sql As String, Ids As Object, KarteiFeld As String, Akt As Object)
    Dim rs As DAO.Recordset
    AbschnittStart Name
    Set rs = Lies(Sql)
    Do While Not rs.EOF
        If Ids.Exists(CLng(rs!ID)) Then
            If KarteiFeld <> "" Then KarteiDazu Akt, rs.Fields(KarteiFeld).Value
            Zeile "{" & Felder(rs) & "}"
        End If
        rs.MoveNext
    Loop
    rs.Close
    AbschnittEnde
End Sub

Private Sub GanzeTabelle(Name As String, Sql As String)
    Dim rs As DAO.Recordset
    AbschnittStart Name
    Set rs = Lies(Sql)
    Do While Not rs.EOF
        Zeile "{" & Felder(rs) & "}"
        rs.MoveNext
    Loop
    rs.Close
    AbschnittEnde
End Sub

Private Sub KarteiAbschnitt(Akt As Object)
    Dim Ansp As Object, Adr As Object, Flg As Object, rs As DAO.Recordset, KID As Long

    mAbschnitt = "kartei"
    Set Ansp = Unterliste(Akt, "SELECT * FROM T_Ansprechpartner ORDER BY KarteiID, ID")
    Set Adr = Unterliste(Akt, "SELECT * FROM T_Adressen ORDER BY KarteiID, ID")
    Set Flg = CreateObject("Scripting.Dictionary")
    Set rs = Lies("SELECT KF.KarteiID, F.Flagname FROM T_KarteiFlags AS KF " & _
                  "INNER JOIN T_Flags AS F ON F.ID = KF.FlagID ORDER BY KF.KarteiID, F.Flagname")
    Do While Not rs.EOF
        If Not IsNull(rs!KarteiID) Then
            KID = rs!KarteiID
            If Akt.Exists(KID) Then Anhaengen Flg, KID, J(rs!Flagname.Value)
        End If
        rs.MoveNext
    Loop
    rs.Close

    AbschnittStart "kartei"
    Set rs = Lies("SELECT K.*, Z.Zahlungsart AS Zahlungsart FROM T_Kartei AS K " & _
                  "LEFT JOIN T_Zahlungsarten AS Z ON Z.ID = K.ZahlartID ORDER BY K.Nr, K.ID")
    Do While Not rs.EOF
        KID = rs!ID
        If Akt.Exists(KID) Then
            Zeile "{" & Felder(rs) & _
                ",""aktivitaet"":" & AktivitaetJson(Akt(KID)) & _
                ",""ansprechpartner"":[" & Wert(Ansp, KID) & "]" & _
                ",""adressen"":[" & Wert(Adr, KID) & "]" & _
                ",""flags"":[" & Wert(Flg, KID) & "]}"
        End If
        rs.MoveNext
    Loop
    rs.Close
    AbschnittEnde
End Sub

Private Sub AbschnittStart(Name As String)
    mSt.WriteText "," & vbCrLf & J(Name) & ":[" & vbCrLf
    mAbschnitt = Name
    mZaehler = 0
End Sub

Private Sub Zeile(Text As String)
    If mZaehler > 0 Then mSt.WriteText "," & vbCrLf
    mSt.WriteText Text
    mZaehler = mZaehler + 1
End Sub

Private Sub AbschnittEnde()
    mSt.WriteText vbCrLf & "]"
    mAnzahl(mAbschnitt) = mZaehler
End Sub

' --- Sammeln

Private Function Lies(Sql As String) As DAO.Recordset
    Set Lies = CurrentDb.OpenRecordset(Sql, dbOpenSnapshot, dbSeeChanges)
End Function

' IDs einer Abfrage (erste Spalte) als Dictionary
Private Function IdMenge(Sql As String) As Object
    Dim rs As DAO.Recordset, D As Object
    Set D = CreateObject("Scripting.Dictionary")
    Set rs = Lies(Sql)
    Do While Not rs.EOF
        Merke D, rs.Fields(0).Value
        rs.MoveNext
    Loop
    rs.Close
    Set IdMenge = D
End Function

Private Sub Merke(D As Object, v As Variant)
    If IsNull(v) Then Exit Sub
    If Not D.Exists(CLng(v)) Then D.Add CLng(v), True
End Sub

' Sql liefert ID, BelegID, ZahlungID. Behält Zeilen, bei denen eine Seite exportiert wird,
' und ergänzt die jeweils andere Seite. Liefert die IDs der behaltenen Zuordnungen.
Private Function Zuordnungen(Sql As String, Belege As Object, Zahlungen As Object) As Object
    Dim rs As DAO.Recordset, D As Object, B As Variant, Z As Variant
    Set D = CreateObject("Scripting.Dictionary")
    Set rs = Lies(Sql)
    Do While Not rs.EOF
        B = rs.Fields(1).Value
        Z = rs.Fields(2).Value
        If Belege.Exists(CLng(Nz(B, 0))) Or Zahlungen.Exists(CLng(Nz(Z, 0))) Then
            Merke D, rs.Fields(0).Value
            Merke Belege, B
            Merke Zahlungen, Z
        End If
        rs.MoveNext
    Loop
    rs.Close
    Set Zuordnungen = D
End Function

' Karteieintrag, auf den ein exportierter Datensatz verweist, kommt mit (ohne eigene Aktivität)
Private Sub KarteiDazu(Akt As Object, v As Variant)
    If IsNull(v) Then Exit Sub
    If Not Akt.Exists(CLng(v)) Then Akt.Add CLng(v), CreateObject("Scripting.Dictionary")
End Sub

' Zählt je Karteieintrag Datensätze ab dem Grenzdatum und merkt sich das letzte Datum.
' Akt: KarteiID -> Dictionary (Art -> Array(Anzahl, LetztesDatum))
Private Sub Aktivitaet(Akt As Object, Art As String, Tabelle As String, KarteiFeld As String, _
                       DatumFeld As String, G As String)
    Dim rs As DAO.Recordset, KID As Long
    Set rs = Lies("SELECT [" & KarteiFeld & "] AS KID, Count(*) AS Anz, Max([" & DatumFeld & "]) AS Letzte " & _
                  "FROM " & Tabelle & " WHERE [" & DatumFeld & "] >= " & G & _
                  " AND [" & KarteiFeld & "] Is Not Null GROUP BY [" & KarteiFeld & "]")
    Do While Not rs.EOF
        KID = rs!KID
        If Not Akt.Exists(KID) Then Akt.Add KID, CreateObject("Scripting.Dictionary")
        Akt(KID).Add Art, Array(rs!Anz.Value, rs!Letzte.Value)
        rs.MoveNext
    Loop
    rs.Close
End Sub

' Karteieinträge mit Text im Memo (Feld Anmerkungen) kommen mit, auch ohne Zuordnungen.
' Nur Leerzeichen, Tabulatoren oder Zeilenumbrüche zählen nicht als Text.
Private Sub MemoEintraege(Akt As Object)
    Dim rs As DAO.Recordset, T As String
    Set rs = Lies("SELECT ID, Anmerkungen FROM T_Kartei WHERE Anmerkungen Is Not Null")
    Do While Not rs.EOF
        T = Replace(Replace(Replace(rs!Anmerkungen.Value, vbCr, ""), vbLf, ""), vbTab, "")
        If Trim(T) <> "" Then KarteiDazu Akt, rs!ID.Value
        rs.MoveNext
    Loop
    rs.Close
End Sub

' Liest eine Tabelle mit Feld KarteiID: KarteiID -> "{...},{...}" (nur exportierte Einträge)
Private Function Unterliste(Akt As Object, Sql As String) As Object
    Dim rs As DAO.Recordset, D As Object, KID As Long
    Set D = CreateObject("Scripting.Dictionary")
    Set rs = Lies(Sql)
    Do While Not rs.EOF
        If Not IsNull(rs!KarteiID) Then
            KID = rs!KarteiID
            If Akt.Exists(KID) Then Anhaengen D, KID, "{" & Felder(rs) & "}"
        End If
        rs.MoveNext
    Loop
    rs.Close
    Set Unterliste = D
End Function

Private Sub Anhaengen(D As Object, KID As Long, Text As String)
    If D.Exists(KID) Then D(KID) = D(KID) & "," & Text Else D.Add KID, Text
End Sub

Private Function Wert(D As Object, KID As Long) As String
    If D.Exists(KID) Then Wert = D(KID)
End Function

Private Function AktivitaetJson(Arten As Object) As String
    Dim Art As Variant, T As String
    For Each Art In Arten.Keys
        T = T & "," & J(CStr(Art)) & ":{""anzahl"":" & J(Arten(Art)(0)) & ",""letzte"":" & J(Arten(Art)(1)) & "}"
    Next Art
    AktivitaetJson = "{" & Mid(T, 2) & "}"
End Function

' --- JSON

' Alle Felder des aktuellen Datensatzes als "Name":Wert
' (ohne Anhänge, Binärdaten und Felder, die nach Passwort aussehen)
Private Function Felder(rs As DAO.Recordset) As String
    Dim F As DAO.Field, T As String, N As String
    For Each F In rs.Fields
        N = LCase(F.Name)
        If InStr(N, "passw") > 0 Or InStr(N, "kennw") > 0 Or InStr(N, "pwd") > 0 Then
            ' nicht exportieren
        Else
            Select Case F.Type
                Case dbBinary, dbLongBinary, dbVarBinary
                Case Is >= 101  ' Anlage- und mehrwertige Felder
                Case Else
                    T = T & "," & J(F.Name) & ":" & J(F.Value)
            End Select
        End If
    Next F
    Felder = Mid(T, 2)
End Function

' Ein Wert als JSON: Text, Zahl (mit Punkt), true/false, Datum als "yyyy-mm-dd" bzw. mit Uhrzeit, sonst null
Private Function J(v As Variant) As String
    Dim s As String
    If IsNull(v) Or IsEmpty(v) Then J = "null": Exit Function
    Select Case VarType(v)
        Case vbBoolean
            J = IIf(v, "true", "false")
        Case vbDate
            If v = Int(v) Then
                J = """" & Format(v, "yyyy-mm-dd") & """"
            Else
                J = """" & Format(v, "yyyy-mm-dd\Thh:nn:ss") & """"
            End If
        Case vbByte, vbInteger, vbLong, vbSingle, vbDouble, vbCurrency, vbDecimal
            s = Trim(Str(v))
            If Left(s, 1) = "." Then s = "0" & s
            If Left(s, 2) = "-." Then s = "-0" & Mid(s, 2)
            J = s
        Case Else
            J = """" & Esc(CStr(v)) & """"
    End Select
End Function

Private Function Esc(ByVal s As String) As String
    Dim i As Integer
    s = Replace(s, "\", "\\")
    s = Replace(s, """", "\""")
    s = Replace(s, vbCrLf, "\n")
    s = Replace(s, vbCr, "\n")
    s = Replace(s, vbLf, "\n")
    s = Replace(s, vbTab, "\t")
    ' übrige Steuerzeichen (selten, daher erst prüfen)
    If s Like "*[" & Chr(1) & "-" & Chr(31) & "]*" Or InStr(s, Chr(0)) > 0 Then
        For i = 0 To 31
            s = Replace(s, Chr(i), "\u00" & Right("0" & Hex(i), 2))
        Next i
    End If
    Esc = s
End Function

' Speichert den Text-Stream als UTF-8 ohne BOM und schließt ihn
Private Sub SpeichereOhneBom(Datei As String)
    Dim bin As Object
    mSt.Position = 3            ' BOM überspringen
    Set bin = CreateObject("ADODB.Stream")
    bin.Type = 1                ' binär
    bin.Open
    mSt.CopyTo bin
    bin.SaveToFile Datei, 2     ' überschreiben
    bin.Close
    mSt.Close
    Set mSt = Nothing
End Sub
