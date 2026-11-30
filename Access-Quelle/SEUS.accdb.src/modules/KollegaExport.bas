Attribute VB_Name = "KollegaExport"
Option Compare Database
Option Explicit

' Export der Kartei nach Kollega als JSON-Datei (UTF-8 ohne BOM).
'
' Exportiert werden nur Karteieinträge, denen in den letzten 7 Jahren etwas zugeordnet war:
' Ausgangsrechnungen, Eingangsrechnungen, Zahlungseingänge, Zahlungsausgänge, Leistungen,
' Lieferscheine, Buchungen oder Verrechnungen. Dazu alle Einträge mit Text im Memo
' (Feld Anmerkungen), auch ohne solche Zuordnungen. Je Eintrag: alle Felder aus T_Kartei,
' die Zahlungsart, Ansprechpartner, Adressen, Markierungen und eine Übersicht, was
' im Zeitraum zugeordnet war (Anzahl und letztes Datum je Art; leer, wenn nur das Memo zählt).
'
' Geschwindigkeit: Jede Tabelle wird nur einmal gruppiert gelesen (auch die Server-Tabelle
' T_Leistungen, ohne Verknüpfung mit lokalen Tabellen), der Rest läuft über Dictionaries.

Private Const JAHRE As Integer = 7

' Startpunkt für den Knopf im Menü
Public Sub KollegaExportStarten()
    Dim Datei As String, Anzahl As Long

    Datei = CurrentProject.Path & "\Kollega_Kartei_" & Format(Date, "yyyy-mm-dd") & ".json"
    Datei = InputBox("Karteieinträge mit Rechnungen, Zahlungen oder Leistungen in den letzten " & JAHRE & _
                     " Jahren oder mit Text im Memo werden als JSON-Datei für Kollega gespeichert." & vbCrLf & vbCrLf & "Datei:", _
                     "Export nach Kollega", Datei)
    If Datei = "" Then Exit Sub

    On Error GoTo Fehler
    If Dir(Datei) <> "" Then
        If MsgBox("Die Datei gibt es schon. Überschreiben?", vbYesNo + vbQuestion, "Export nach Kollega") <> vbYes Then Exit Sub
    End If

    DoCmd.Hourglass True
    Anzahl = ExportiereKartei(Datei)
    DoCmd.Hourglass False
    MsgBox Anzahl & " Karteieinträge exportiert:" & vbCrLf & Datei, vbInformation, "Export nach Kollega"
    Exit Sub

Fehler:
    DoCmd.Hourglass False
    MsgBox "Export abgebrochen." & vbCrLf & vbCrLf & "Fehler: " & Err.Description, vbCritical, "Export nach Kollega"
End Sub

' Schreibt die Datei und liefert die Anzahl der exportierten Karteieinträge
Public Function ExportiereKartei(Datei As String) As Long
    Dim Grenze As Date, Akt As Object, Ansp As Object, Adr As Object, Flg As Object
    Dim rs As DAO.Recordset, KID As Long, Teile() As String, n As Long

    Grenze = DateAdd("yyyy", -JAHRE, Date)

    ' Welche Karteieinträge hatten im Zeitraum etwas zugeordnet?
    Set Akt = CreateObject("Scripting.Dictionary")
    Aktivitaet Akt, "Rechnungen", "T_Rechnungen", "KarteiID", "Datum", Grenze
    Aktivitaet Akt, "Eingangsrechnungen", "T_EingangsRechnungen", "LiefKarteiID", "Datum", Grenze
    Aktivitaet Akt, "Zahlungseingänge", "[T_Zahlungseingänge]", "KarteiID", "Datum", Grenze
    Aktivitaet Akt, "Zahlungsausgänge", "[T_Zahlungsausgänge]", "KarteiID", "Datum", Grenze
    Aktivitaet Akt, "Leistungen", "T_Leistungen", "KarteiID", "Datum", Grenze
    Aktivitaet Akt, "Lieferscheine", "T_Lieferscheine", "KarteiID", "Datum", Grenze
    Aktivitaet Akt, "Buchungen", "T_Buchungen", "KarteiID", "Datum", Grenze
    Aktivitaet Akt, "Verrechnungen", "T_VerrechnungKunden", "KarteiID", "DatumBis", Grenze
    MemoEintraege Akt

    ' Unterlisten je Karteieintrag
    Set Ansp = Unterliste(Akt, "SELECT * FROM T_Ansprechpartner ORDER BY KarteiID, ID")
    Set Adr = Unterliste(Akt, "SELECT * FROM T_Adressen ORDER BY KarteiID, ID")
    Set Flg = CreateObject("Scripting.Dictionary")
    Set rs = CurrentDb.OpenRecordset("SELECT KF.KarteiID, F.Flagname FROM T_KarteiFlags AS KF " & _
             "INNER JOIN T_Flags AS F ON F.ID = KF.FlagID ORDER BY KF.KarteiID, F.Flagname", dbOpenSnapshot)
    Do While Not rs.EOF
        If Not IsNull(rs!KarteiID) Then
            KID = rs!KarteiID
            If Akt.Exists(KID) Then Anhaengen Flg, KID, J(rs!Flagname.Value)
        End If
        rs.MoveNext
    Loop
    rs.Close

    ' Karteieinträge
    ReDim Teile(0 To 99)
    Set rs = CurrentDb.OpenRecordset("SELECT K.*, Z.Zahlungsart AS Zahlungsart FROM T_Kartei AS K " & _
             "LEFT JOIN T_Zahlungsarten AS Z ON Z.ID = K.ZahlartID ORDER BY K.Nr, K.ID", dbOpenSnapshot)
    Do While Not rs.EOF
        KID = rs!ID
        If Akt.Exists(KID) Then
            If n > UBound(Teile) Then ReDim Preserve Teile(0 To 2 * n)
            Teile(n) = "{" & Felder(rs) & _
                ",""aktivitaet"":" & AktivitaetJson(Akt(KID)) & _
                ",""ansprechpartner"":[" & Wert(Ansp, KID) & "]" & _
                ",""adressen"":[" & Wert(Adr, KID) & "]" & _
                ",""flags"":[" & Wert(Flg, KID) & "]}"
            n = n + 1
        End If
        rs.MoveNext
    Loop
    rs.Close

    If n > 0 Then ReDim Preserve Teile(0 To n - 1) Else ReDim Teile(0 To 0)
    SchreibeUtf8 Datei, "{""quelle"":""SEUS""" & _
        ",""exportiertAm"":" & J(Now) & _
        ",""zeitraumAb"":" & J(Grenze) & _
        ",""anzahl"":" & n & _
        "," & vbCrLf & """kartei"":[" & vbCrLf & Join(Teile, "," & vbCrLf) & vbCrLf & "]}" & vbCrLf
    ExportiereKartei = n
End Function

' --- Sammeln

' Zählt je Karteieintrag Datensätze ab Grenze und merkt sich das letzte Datum.
' Akt: KarteiID -> Dictionary (Art -> Array(Anzahl, LetztesDatum))
Private Sub Aktivitaet(Akt As Object, Art As String, Tabelle As String, KarteiFeld As String, _
                       DatumFeld As String, Grenze As Date)
    Dim rs As DAO.Recordset, KID As Long
    Set rs = CurrentDb.OpenRecordset("SELECT [" & KarteiFeld & "] AS KID, Count(*) AS Anz, Max([" & DatumFeld & "]) AS Letzte " & _
             "FROM " & Tabelle & " WHERE [" & DatumFeld & "] >= " & Format(Grenze, "\#mm\/dd\/yyyy\#") & _
             " AND [" & KarteiFeld & "] Is Not Null GROUP BY [" & KarteiFeld & "]", dbOpenSnapshot, dbSeeChanges)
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
    Dim rs As DAO.Recordset, KID As Long, T As String
    Set rs = CurrentDb.OpenRecordset("SELECT ID, Anmerkungen FROM T_Kartei WHERE Anmerkungen Is Not Null", dbOpenSnapshot)
    Do While Not rs.EOF
        T = Replace(Replace(Replace(rs!Anmerkungen.Value, vbCr, ""), vbLf, ""), vbTab, "")
        If Trim(T) <> "" Then
            KID = rs!ID
            If Not Akt.Exists(KID) Then Akt.Add KID, CreateObject("Scripting.Dictionary")
        End If
        rs.MoveNext
    Loop
    rs.Close
End Sub

' Liest eine Tabelle mit Feld KarteiID: KarteiID -> "{...},{...}" (nur exportierte Einträge)
Private Function Unterliste(Akt As Object, Sql As String) As Object
    Dim rs As DAO.Recordset, D As Object, KID As Long
    Set D = CreateObject("Scripting.Dictionary")
    Set rs = CurrentDb.OpenRecordset(Sql, dbOpenSnapshot)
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

' Alle Felder des aktuellen Datensatzes als "Name":Wert (ohne Anhänge und Binärdaten)
Private Function Felder(rs As DAO.Recordset) As String
    Dim F As DAO.Field, T As String
    For Each F In rs.Fields
        Select Case F.Type
            Case dbBinary, dbLongBinary, dbVarBinary
            Case Is >= 101  ' Anlage- und mehrwertige Felder
            Case Else
                T = T & "," & J(F.Name) & ":" & J(F.Value)
        End Select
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

' Speichert Text als UTF-8 ohne BOM
Private Sub SchreibeUtf8(Datei As String, Text As String)
    Dim st As Object, bin As Object
    Set st = CreateObject("ADODB.Stream")
    st.Type = 2                 ' Text
    st.Charset = "utf-8"
    st.Open
    st.WriteText Text
    st.Position = 3             ' BOM überspringen
    Set bin = CreateObject("ADODB.Stream")
    bin.Type = 1                ' binär
    bin.Open
    st.CopyTo bin
    bin.SaveToFile Datei, 2     ' überschreiben
    bin.Close
    st.Close
End Sub
