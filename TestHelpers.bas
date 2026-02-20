Attribute VB_Name = "TestHelpers"
Option Explicit

' ========================================
' Test- und Hilfsfunktionen
' ========================================

' Erstellt Testdaten im Quelle-Sheet
Public Sub ErstelleTestdaten()
    Dim wsQuelle As Worksheet
    Dim i As Long

    Set wsQuelle = ThisWorkbook.Worksheets(Config.SHEET_QUELLE)

    ' Leere das Sheet (außer Header)
    wsQuelle.Cells.Clear

    ' Header erstellen
    wsQuelle.Cells(1, 1).Value = "Location ID"
    wsQuelle.Cells(1, 2).Value = "Depth Top"
    wsQuelle.Cells(1, 3).Value = "Depth Base"
    wsQuelle.Cells(1, 4).Value = "Legend Code"

    ' Testdaten
    i = 2
    wsQuelle.Cells(i, 1).Value = "BK 10": wsQuelle.Cells(i, 2).Value = 0
    wsQuelle.Cells(i, 3).Value = 1: wsQuelle.Cells(i, 4).Value = "Sand, kiesig, feucht, kalkhaltig"
    i = i + 1

    wsQuelle.Cells(i, 1).Value = "BK 10": wsQuelle.Cells(i, 2).Value = 1
    wsQuelle.Cells(i, 3).Value = 5: wsQuelle.Cells(i, 4).Value = "Ton bis Schluff, nass, sehr kalkhaltig"
    i = i + 1

    wsQuelle.Cells(i, 1).Value = "BK 11": wsQuelle.Cells(i, 2).Value = 0
    wsQuelle.Cells(i, 3).Value = 2: wsQuelle.Cells(i, 4).Value = "Kies/Sand, trocken, nicht kalkhaltig"
    i = i + 1

    wsQuelle.Cells(i, 1).Value = "BK 12": wsQuelle.Cells(i, 2).Value = 0
    wsQuelle.Cells(i, 3).Value = 3: wsQuelle.Cells(i, 4).Value = "Sand, sandig bis tonig, feucht"
    i = i + 1

    wsQuelle.Cells(i, 1).Value = "BK 13": wsQuelle.Cells(i, 2).Value = 0
    wsQuelle.Cells(i, 3).Value = 1: wsQuelle.Cells(i, 4).Value = "Ton, kiesig, kalkhaltig"
    i = i + 1

    ' Formatierung
    With wsQuelle.Rows(1)
        .Font.Bold = True
        .Interior.Color = RGB(200, 200, 200)
    End With

    wsQuelle.Columns.AutoFit

    MsgBox "Testdaten wurden im Quelle-Sheet erstellt!", vbInformation
End Sub

' Validiert die gesamte Konfiguration
Public Sub ValidiereAlles()
    Dim fehlerText As String
    Dim wsQuelle As Worksheet, wsMapping As Worksheet, wsZiel As Worksheet

    On Error GoTo ErrorHandler

    fehlerText = ""

    ' Prüfe ob Sheets existieren
    On Error Resume Next
    Set wsQuelle = ThisWorkbook.Worksheets(Config.SHEET_QUELLE)
    If wsQuelle Is Nothing Then
        fehlerText = fehlerText & "Sheet '" & Config.SHEET_QUELLE & "' fehlt!" & vbCrLf
    End If

    Set wsMapping = ThisWorkbook.Worksheets(Config.SHEET_MAPPING)
    If wsMapping Is Nothing Then
        fehlerText = fehlerText & "Sheet '" & Config.SHEET_MAPPING & "' fehlt!" & vbCrLf
    End If

    Set wsZiel = ThisWorkbook.Worksheets(Config.SHEET_ZIEL)
    If wsZiel Is Nothing Then
        fehlerText = fehlerText & "Sheet '" & Config.SHEET_ZIEL & "' fehlt!" & vbCrLf
    End If
    On Error GoTo ErrorHandler

    ' Prüfe Mapping-Tabelle
    If Not wsMapping Is Nothing Then
        Dim mappingFehler As String
        mappingFehler = Config.ValidiereMappingTabelle(wsMapping)
        If mappingFehler <> "" Then
            fehlerText = fehlerText & vbCrLf & "Mapping-Fehler:" & vbCrLf & mappingFehler
        End If
    End If

    ' Prüfe Quelle-Daten
    If Not wsQuelle Is Nothing Then
        If wsQuelle.Cells(1, 1).Value = "" Then
            fehlerText = fehlerText & "Quelle-Sheet ist leer (kein Header)!" & vbCrLf
        End If
    End If

    ' Ergebnis anzeigen
    If fehlerText = "" Then
        MsgBox "Validierung erfolgreich! Alle Voraussetzungen sind erfüllt.", vbInformation, "Validierung OK"
    Else
        MsgBox "Validierung fehlgeschlagen:" & vbCrLf & vbCrLf & fehlerText, vbCritical, "Validierungs-Fehler"
    End If

    Exit Sub

ErrorHandler:
    MsgBox "Fehler bei Validierung: " & Err.Description, vbCritical
End Sub

' Zeigt Statistiken über die Mapping-Tabelle
Public Sub ZeigeStatistiken()
    Dim wsMapping As Worksheet
    Dim lastRow As Long
    Dim i As Long
    Dim zielgruppen As Object
    Dim zielgruppe As String
    Dim statistik As String

    Set wsMapping = ThisWorkbook.Worksheets(Config.SHEET_MAPPING)
    Set zielgruppen = CreateObject("Scripting.Dictionary")

    lastRow = wsMapping.Cells(wsMapping.Rows.Count, Config.COL_MAPPING_BEGRIFF).End(xlUp).Row

    ' Zähle Einträge pro Zielgruppe
    For i = 2 To lastRow
        zielgruppe = Trim(wsMapping.Cells(i, Config.COL_MAPPING_ZIELGRUPPE).Value)
        If zielgruppe <> "" Then
            If zielgruppen.Exists(zielgruppe) Then
                zielgruppen(zielgruppe) = zielgruppen(zielgruppe) + 1
            Else
                zielgruppen.Add zielgruppe, 1
            End If
        End If
    Next i

    ' Statistik erstellen
    statistik = "Mapping-Statistik:" & vbCrLf & vbCrLf
    statistik = statistik & "Gesamt: " & (lastRow - 1) & " Begriffe" & vbCrLf & vbCrLf

    Dim key As Variant
    For Each key In zielgruppen.Keys
        statistik = statistik & key & ": " & zielgruppen(key) & vbCrLf
    Next key

    MsgBox statistik, vbInformation, "Statistiken"
End Sub

' Exportiert das Ziel-Sheet als CSV
Public Sub ExportiereZielAlsCSV()
    Dim wsZiel As Worksheet
    Dim savePath As String
    Dim defaultPath As String

    Set wsZiel = ThisWorkbook.Worksheets(Config.SHEET_ZIEL)

    ' Dialog für Speicherort
    defaultPath = ThisWorkbook.Path & "\Ergebnis_" & Format(Now, "yyyymmdd_hhnnss") & ".csv"

    savePath = Application.GetSaveAsFilename( _
        InitialFileName:=defaultPath, _
        FileFilter:="CSV Dateien (*.csv), *.csv", _
        Title:="Ziel-Sheet exportieren")

    If savePath = "False" Then Exit Sub ' Abbruch

    ' Export
    On Error GoTo ErrorHandler
    Application.ScreenUpdating = False

    ' Temporäre Kopie erstellen und als CSV speichern
    Dim wbTemp As Workbook
    Set wbTemp = Workbooks.Add
    wsZiel.UsedRange.Copy wbTemp.Sheets(1).Range("A1")

    Application.DisplayAlerts = False
    wbTemp.SaveAs Filename:=savePath, FileFormat:=xlCSV, Local:=True
    wbTemp.Close SaveChanges:=False
    Application.DisplayAlerts = True

    Application.ScreenUpdating = True

    MsgBox "Ziel-Sheet wurde erfolgreich exportiert nach:" & vbCrLf & savePath, vbInformation

    Exit Sub

ErrorHandler:
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    MsgBox "Fehler beim Exportieren: " & Err.Description, vbCritical
End Sub

' Bereinigt das Ziel-Sheet (behält nur Header)
Public Sub BereinigeZielSheet()
    Dim wsZiel As Worksheet
    Dim antwort As VbMsgBoxResult

    Set wsZiel = ThisWorkbook.Worksheets(Config.SHEET_ZIEL)

    antwort = MsgBox("Wirklich alle Daten im Ziel-Sheet löschen (außer Header)?", vbQuestion + vbYesNo, "Bestätigung")

    If antwort = vbYes Then
        ' Alles außer Header-Zeile löschen
        If wsZiel.Rows.Count > 1 Then
            wsZiel.Rows("2:" & wsZiel.Rows.Count).Delete
        End If

        MsgBox "Ziel-Sheet wurde bereinigt.", vbInformation
    End If
End Sub

' Test-Routine: Verarbeite nur erste Zeile
Public Sub TestErsteZeile()
    Dim wsQuelle As Worksheet, wsMapping As Worksheet, wsZiel As Worksheet
    Dim beschreibung As String
    Dim mappingDict As Object
    Dim zielSpalten As Object

    On Error GoTo ErrorHandler

    Set wsQuelle = ThisWorkbook.Worksheets(Config.SHEET_QUELLE)
    Set wsMapping = ThisWorkbook.Worksheets(Config.SHEET_MAPPING)
    Set wsZiel = ThisWorkbook.Worksheets(Config.SHEET_ZIEL)

    ' Mapping laden
    Set mappingDict = LoadMappingFromConfig(wsMapping)
    Set zielSpalten = LoadZielSpaltenFromConfig(wsZiel)

    ' Erste Datenzeile (Zeile 2)
    beschreibung = Trim(wsQuelle.Cells(2, Config.COL_QUELLE_BESCHREIBUNG).Value)

    If beschreibung = "" Then
        MsgBox "Keine Beschreibung in Zeile 2 gefunden!", vbExclamation
        Exit Sub
    End If

    ' Ziel-Sheet Header prüfen
    If wsZiel.Cells(1, 1).Value = "" Then
        MsgBox "Ziel-Sheet hat keinen Header! Bitte erst Verarbeitung durchführen oder Header manuell erstellen.", vbExclamation
        Exit Sub
    End If

    ' Bereinige Ziel (außer Header)
    Call BereinigeZielSheet

    ' Verarbeite nur erste Zeile
    Debug.Print "=== TEST: Erste Zeile ==="
    Debug.Print "Beschreibung: " & beschreibung

    ' Dummy-Aufruf (vereinfacht)
    MsgBox "Test würde folgende Beschreibung verarbeiten:" & vbCrLf & vbCrLf & beschreibung & vbCrLf & vbCrLf & _
           "Führen Sie stattdessen die Hauptprozedur 'VerarbeiteBodendaten' aus.", vbInformation

    Exit Sub

ErrorHandler:
    MsgBox "Fehler: " & Err.Description, vbCritical
End Sub

' Hilfsfunktion: Mapping laden (vereinfacht)
Private Function LoadMappingFromConfig(wsMapping As Worksheet) As Object
    ' Vereinfachte Version - siehe BodenMappingProcessor.LadeMappingTabelle
    Set LoadMappingFromConfig = CreateObject("Scripting.Dictionary")
End Function

' Hilfsfunktion: Zielspalten laden (vereinfacht)
Private Function LoadZielSpaltenFromConfig(wsZiel As Worksheet) As Object
    ' Vereinfachte Version - siehe BodenMappingProcessor.ErstelleZielSpaltenStruktur
    Set LoadZielSpaltenFromConfig = CreateObject("Scripting.Dictionary")
End Function

' Zeigt Debug-Informationen für eine Beschreibung
Public Sub DebugBeschreibung()
    Dim beschreibung As String
    Dim begriffe() As String
    Dim i As Long
    Dim ausgabe As String
    Dim wsMapping As Worksheet
    Dim mappingDict As Object

    beschreibung = InputBox("Geben Sie eine Beschreibung ein zum Testen:", "Debug Beschreibung", "Sand, braun-grau, feucht")

    If beschreibung = "" Then Exit Sub

    On Error GoTo ErrorHandler

    ' Mapping-Tabelle laden für Farbprüfung
    Set wsMapping = ThisWorkbook.Worksheets(Config.SHEET_MAPPING)
    Set mappingDict = CreateObject("Scripting.Dictionary")
    mappingDict.CompareMode = 1

    Dim lastRow As Long
    Dim j As Long
    Dim begriff As String, kategorie As String, rang As Long
    Dim code As String, zielgruppe As String

    lastRow = wsMapping.Cells(wsMapping.Rows.Count, 1).End(xlUp).Row

    For j = 2 To lastRow
        begriff = Trim(wsMapping.Cells(j, Config.COL_MAPPING_BEGRIFF).Value)
        kategorie = Trim(wsMapping.Cells(j, Config.COL_MAPPING_KATEGORIE).Value)
        rang = CLng(wsMapping.Cells(j, Config.COL_MAPPING_RANG).Value)
        code = Trim(wsMapping.Cells(j, Config.COL_MAPPING_CODE).Value)
        zielgruppe = Trim(wsMapping.Cells(j, Config.COL_MAPPING_ZIELGRUPPE).Value)

        If begriff <> "" Then
            mappingDict(LCase(begriff)) = Array(kategorie, rang, code, zielgruppe)
        End If
    Next j

    ' Text zerlegen mit neuer Funktion (über Immediate Window ausgeben)
    Debug.Print "=== DEBUG BESCHREIBUNG ==="
    Debug.Print "Original: " & beschreibung

    ' Schritt 1: Farb-Bindestriche behandeln
    Dim nachFarbTrennung As String
    nachFarbTrennung = BehandleFarbBindestricheDebug(beschreibung, mappingDict)
    Debug.Print "Nach Farb-Trennung: " & nachFarbTrennung

    ' Schritt 2: Standard-Trennzeichen
    Dim temp As String
    temp = nachFarbTrennung
    temp = Replace(temp, " bis ", ";")
    temp = Replace(temp, "/", ";")
    temp = Replace(temp, ",", ";")
    Debug.Print "Nach Standard-Trennung: " & temp

    begriffe = Split(temp, ";")

    ausgabe = "Beschreibung:" & vbCrLf & beschreibung & vbCrLf & vbCrLf
    ausgabe = ausgabe & "Zerlegte Begriffe:" & vbCrLf

    For i = LBound(begriffe) To UBound(begriffe)
        ausgabe = ausgabe & (i + 1) & ". '" & Trim(begriffe(i)) & "'" & vbCrLf
    Next i

    Debug.Print "=== ENDE DEBUG ==="

    MsgBox ausgabe, vbInformation, "Debug-Ausgabe"
    Exit Sub

ErrorHandler:
    MsgBox "Fehler: " & Err.Description, vbCritical
End Sub

' Hilfsfunktion für Debug (simuliert BehandleFarbBindestriche aus BodenMappingProcessor)
Private Function BehandleFarbBindestricheDebug(text As String, mappingDict As Object) As String
    Dim result As String
    Dim bindestrichPos As Long
    Dim vorher As String, nachher As String
    Dim farbDict As Object

    ' Farb-Cache aufbauen
    Set farbDict = CreateObject("Scripting.Dictionary")
    farbDict.CompareMode = 1

    Dim mappingKey As Variant
    For Each mappingKey In mappingDict.Keys
        If LCase(Trim(mappingDict(mappingKey)(0))) = "farbe" Then
            farbDict.Add mappingKey, True
        End If
    Next mappingKey

    result = text

    ' Alle Bindestriche durchgehen
    Do While InStr(result, "-") > 0
        bindestrichPos = InStr(result, "-")

        vorher = ExtrahiereWortVorDebug(result, bindestrichPos)
        nachher = ExtrahiereWortNachDebug(result, bindestrichPos)

        Debug.Print "  Bindestrich bei Position " & bindestrichPos & ": '" & vorher & "' - '" & nachher & "'"

        If vorher <> "" And nachher <> "" Then
            If farbDict.Exists(LCase(Trim(vorher))) And farbDict.Exists(LCase(Trim(nachher))) Then
                ' Beide sind Farben
                Debug.Print "    -> Beide sind Farben! Ersetze durch Semikolon"
                result = Left(result, bindestrichPos - 1) & ";" & Mid(result, bindestrichPos + 1)
            Else
                ' Keine Farben
                Debug.Print "    -> Keine Farben (vorher: " & farbDict.Exists(LCase(Trim(vorher))) & ", nachher: " & farbDict.Exists(LCase(Trim(nachher))) & ")"
                result = Left(result, bindestrichPos - 1) & Chr(1) & Mid(result, bindestrichPos + 1)
            End If
        Else
            result = Left(result, bindestrichPos - 1) & Chr(1) & Mid(result, bindestrichPos + 1)
        End If
    Loop

    ' Platzhalter zurück
    BehandleFarbBindestricheDebug = Replace(result, Chr(1), "-")
End Function

Private Function ExtrahiereWortVorDebug(text As String, position As Long) As String
    If position <= 1 Then
        ExtrahiereWortVorDebug = ""
        Exit Function
    End If

    Dim startPos As Long
    Dim i As Long

    startPos = position - 1
    For i = position - 1 To 1 Step -1
        If Mid(text, i, 1) = " " Or Mid(text, i, 1) = "," Or Mid(text, i, 1) = ";" Or Mid(text, i, 1) = "/" Then
            startPos = i + 1
            Exit For
        End If
        If i = 1 Then startPos = 1
    Next i

    ExtrahiereWortVorDebug = Trim(Mid(text, startPos, position - startPos))
End Function

Private Function ExtrahiereWortNachDebug(text As String, position As Long) As String
    Dim textLen As Long
    textLen = Len(text)

    If position >= textLen Then
        ExtrahiereWortNachDebug = ""
        Exit Function
    End If

    Dim endPos As Long
    Dim i As Long

    endPos = position + 1
    For i = position + 1 To textLen
        If Mid(text, i, 1) = " " Or Mid(text, i, 1) = "," Or Mid(text, i, 1) = ";" Or Mid(text, i, 1) = "/" Then
            endPos = i - 1
            Exit For
        End If
        If i = textLen Then endPos = textLen
    Next i

    ExtrahiereWortNachDebug = Trim(Mid(text, position + 1, endPos - position))
End Function
