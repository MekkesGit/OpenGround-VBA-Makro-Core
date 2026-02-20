Attribute VB_Name = "BodenMappingProcessor"
Option Explicit

' Cached Dictionary für Farbprüfung
Private m_FarbDict As Object
' Cached Dictionary für Kornform-Prüfung
Private m_KornformDict As Object

' Hauptprozedur zum Verarbeiten der Bodenbeschreibungen
Public Sub VerarbeiteBodendaten()
    On Error GoTo ErrorHandler

    Dim wsQuelle As Worksheet, wsMapping As Worksheet, wsZiel As Worksheet
    Dim lastRowQuelle As Long, lastRowMapping As Long
    Dim i As Long
    Dim beschreibung As String
    Dim mappingDict As Object
    Dim zielSpalten As Object
    Dim anzahlVorhandeneDaten As Long
    Dim fortfahren As Boolean

    ' Worksheets referenzieren
    Set wsQuelle = ThisWorkbook.Worksheets("Quelle")
    Set wsMapping = ThisWorkbook.Worksheets("Mapping")
    Set wsZiel = ThisWorkbook.Worksheets("Ziel")

    ' Mapping-Tabelle einlesen
    Set mappingDict = LadeMappingTabelle(wsMapping)

    ' Cache zurücksetzen für aktualisiertes Mapping
    Set m_FarbDict = Nothing
    Set m_KornformDict = Nothing

    ' Ziel-Sheet vorbereiten (Header kopieren falls nötig)
    VorbereitungZielSheet wsZiel

    ' Ziel-Spalten-Struktur definieren (basierend auf Header-Zeile)
    Set zielSpalten = ErstelleZielSpaltenStruktur(wsZiel)

    ' Validierung: Dictionary muss mindestens 3 Spalten enthalten
    If zielSpalten.Count < 3 Then
        MsgBox "FEHLER: Ziel-Sheet Header konnte nicht korrekt geladen werden!" & vbCrLf & _
               "Gefundene Spalten: " & zielSpalten.Count & vbCrLf & vbCrLf & _
               "Bitte prüfen Sie die Header-Struktur im Ziel-Sheet.", vbCritical
        Exit Sub
    End If

    ' Prüfung auf vorhandene Daten im Ziel-Sheet
    anzahlVorhandeneDaten = PruefeZielSheetAufDaten(wsZiel)

    If anzahlVorhandeneDaten > 0 Then
        ' Daten vorhanden → Benutzer fragen
        fortfahren = FrageBenutzerDatenLoeschen(wsZiel, anzahlVorhandeneDaten)

        If Not fortfahren Then
            ' Benutzer hat abgebrochen
            MsgBox "Verarbeitung wurde abgebrochen. Keine Daten wurden geändert.", vbInformation
            Exit Sub
        End If
        ' Wenn fortfahren = True, dann wurden Daten gelöscht und wir fahren fort
    End If

    ' Letzte Zeile in Quelle finden
    lastRowQuelle = wsQuelle.Cells(wsQuelle.Rows.Count, 1).End(xlUp).Row

    ' Fortschrittsanzeige
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual

    ' Durch alle Zeilen der Quelle iterieren
    For i = 2 To lastRowQuelle ' Zeile 1 = Header
        ' Bodenbeschreibung aus Quelle lesen (Legend Code in Spalte D)
        beschreibung = Trim(wsQuelle.Cells(i, Config.COL_QUELLE_BESCHREIBUNG).Value)

        If beschreibung <> "" Then
            ' Verarbeite diese Zeile
            VerarbeiteZeile wsQuelle, i, beschreibung, mappingDict, wsZiel, zielSpalten
        End If
    Next i

    ' Cleanup
    Application.ScreenUpdating = True
    Application.Calculation = xlCalculationAutomatic

    MsgBox "Verarbeitung abgeschlossen! " & (lastRowQuelle - 1) & " Zeilen wurden verarbeitet.", vbInformation
    Exit Sub

ErrorHandler:
    Application.ScreenUpdating = True
    Application.Calculation = xlCalculationAutomatic
    MsgBox "Fehler beim Verarbeiten: " & Err.Description & " (Zeile: " & i & ")", vbCritical
End Sub

' Lädt die Mapping-Tabelle in ein Dictionary
Private Function LadeMappingTabelle(wsMapping As Worksheet) As Object
    Dim mappingDict As Object
    Dim lastRow As Long
    Dim i As Long
    Dim begriff As String, kategorie As String, rang As Long
    Dim code As String, zielgruppe As String

    Set mappingDict = CreateObject("Scripting.Dictionary")
    mappingDict.CompareMode = 1 ' Textvergleich nicht case-sensitiv

    ' Letzte Zeile in Mapping finden
    lastRow = wsMapping.Cells(wsMapping.Rows.Count, 1).End(xlUp).Row

    ' Annahme: Spalten in Mapping-Tabelle:
    ' A = Begriff
    ' B = Kategorie
    ' C = Rang
    ' D = Code
    ' E = Zielgruppe

    For i = 2 To lastRow ' Zeile 1 = Header
        begriff = Trim(wsMapping.Cells(i, Config.COL_MAPPING_BEGRIFF).Value)
        kategorie = Trim(wsMapping.Cells(i, Config.COL_MAPPING_KATEGORIE).Value)
        rang = CLng(wsMapping.Cells(i, Config.COL_MAPPING_RANG).Value)
        code = Trim(wsMapping.Cells(i, Config.COL_MAPPING_CODE).Value)
        zielgruppe = Trim(wsMapping.Cells(i, Config.COL_MAPPING_ZIELGRUPPE).Value)

        If begriff <> "" Then
            ' Dictionary: Key = Begriff (lowercase für case-insensitive)
            ' Value = Array mit Kategorie, Rang, Code, Zielgruppe
            mappingDict(LCase(begriff)) = Array(kategorie, rang, code, zielgruppe)
        End If
    Next i

    Set LadeMappingTabelle = mappingDict
End Function

' Erstellt die Ziel-Spalten-Struktur basierend auf Header
Private Function ErstelleZielSpaltenStruktur(wsZiel As Worksheet) As Object
    Dim zielSpalten As Object
    Dim lastCol As Long
    Dim i As Long
    Dim headerName As String

    Set zielSpalten = CreateObject("Scripting.Dictionary")

    ' Letzte Spalte finden
    lastCol = wsZiel.Cells(1, wsZiel.Columns.Count).End(xlToLeft).Column

    ' Alle Header-Namen mit Spaltennummer speichern
    For i = 1 To lastCol
        headerName = Trim(wsZiel.Cells(1, i).Value)
        If headerName <> "" Then
            zielSpalten(headerName) = i
        End If
    Next i

    Set ErstelleZielSpaltenStruktur = zielSpalten
End Function

' Bereitet das Ziel-Sheet vor
Private Sub VorbereitungZielSheet(wsZiel As Worksheet)
    ' Optional: Header-Zeile anlegen falls noch nicht vorhanden
    ' Oder Sheet leeren außer Header
    ' Hier: nur sicherstellen dass Header in Zeile 1 ist

    If wsZiel.Cells(1, 1).Value = "" Then
        ' Header anlegen
        AnlegenZielHeader wsZiel
    End If
End Sub

' Prüft ob das Ziel-Sheet bereits Daten enthält (Zeilen > 1)
Private Function PruefeZielSheetAufDaten(wsZiel As Worksheet) As Long
    Dim lastRow As Long

    ' Letzte beschriebene Zeile finden
    lastRow = wsZiel.Cells(wsZiel.Rows.Count, 1).End(xlUp).Row

    ' Wenn nur Header (Zeile 1) oder gar nichts vorhanden, Return 0
    If lastRow <= 1 Then
        PruefeZielSheetAufDaten = 0
    Else
        PruefeZielSheetAufDaten = lastRow - 1  ' Anzahl Datenzeilen (ohne Header)
    End If
End Function

' Fragt den Benutzer ob vorhandene Daten gelöscht werden sollen
' Returns: True = Weiter verarbeiten, False = Abbrechen
Private Function FrageBenutzerDatenLoeschen(wsZiel As Worksheet, anzahlZeilen As Long) As Boolean
    Dim antwort As VbMsgBoxResult
    Dim lastRow As Long

    ' MessageBox mit Ja/Nein-Frage
    antwort = MsgBox("Das Ziel-Sheet enthält bereits " & anzahlZeilen & " Datenzeile(n)." & vbCrLf & vbCrLf & _
                     "Sollen diese Daten gelöscht werden, bevor neue Daten verarbeitet werden?", _
                     vbQuestion + vbYesNo + vbDefaultButton2, _
                     "Vorhandene Daten gefunden")

    If antwort = vbYes Then
        ' Datenzeilen löschen (ab Zeile 2 bis Ende)
        lastRow = wsZiel.Cells(wsZiel.Rows.Count, 1).End(xlUp).Row

        If lastRow > 1 Then
            ' Zeilen 2 bis lastRow löschen
            wsZiel.Rows("2:" & lastRow).Delete Shift:=xlUp
        End If

        FrageBenutzerDatenLoeschen = True ' Weiter verarbeiten
    Else
        FrageBenutzerDatenLoeschen = False ' Abbrechen
    End If
End Function

' Legt den Header im Ziel-Sheet an
Private Sub AnlegenZielHeader(wsZiel As Worksheet)
    Dim headers() As String
    Dim i As Long

    ' Header-Definition basierend auf "Field Geological Descriptions.csv"
    headers = Split("Location ID;Depth Top;Depth Base;Common Name;Type;" & _
                    "Primary Soil 1;Primary Soil 2;" & _
                    "Secondary Soil 1a;Secondary Soil 1b;Secondary Soil 2a;Secondary Soil 2b;Secondary Soil 3a;Secondary Soil 3b;" & _
                    "Remarks;" & _
                    "Consistency 1;Consistency 2;" & _
                    "Particle Angularity 1;Particle Angularity 2;" & _
                    "Colour 1;Colour 2;Colour 3;" & _
                    "Moisture 1;Moisture 2;Moisture 3;" & _
                    "Classification 1;Classification 2;Classification 3;" & _
                    "Carbonate Content 1;Carbonate Content 2;Carbonate Content 3;" & _
                    "Weathering 1;Weathering 2;Weathering 3", ";")

    For i = LBound(headers) To UBound(headers)
        wsZiel.Cells(1, i + 1).Value = headers(i)
    Next i

    ' Header formatieren
    With wsZiel.Rows(1)
        .Font.Bold = True
        .Interior.Color = RGB(200, 200, 200)
    End With
End Sub

' Verarbeitet eine einzelne Zeile
Private Sub VerarbeiteZeile(wsQuelle As Worksheet, rowNum As Long, _
                           beschreibung As String, _
                           mappingDict As Object, _
                           wsZiel As Worksheet, _
                           zielSpalten As Object)

    Dim zielRow As Long
    Dim begriffe() As String
    Dim gefundeneMappings As Collection
    Dim i As Long, j As Long
    Dim begriff As String
    Dim mappingData As Variant
    Dim nichtGefunden As String

    ' Nächste freie Zeile im Ziel finden
    zielRow = wsZiel.Cells(wsZiel.Rows.Count, 1).End(xlUp).Row + 1

    ' Spalten A, B, C von Quelle nach Ziel kopieren
    ' Location ID, Depth Top, Depth Base
    wsZiel.Cells(zielRow, 1).Value = wsQuelle.Cells(rowNum, Config.COL_QUELLE_LOCATION_ID).Value ' Location ID
    wsZiel.Cells(zielRow, 2).Value = wsQuelle.Cells(rowNum, Config.COL_QUELLE_DEPTH_TOP).Value ' Depth Top
    wsZiel.Cells(zielRow, 3).Value = wsQuelle.Cells(rowNum, Config.COL_QUELLE_DEPTH_BASE).Value ' Depth Base

    ' Optional: Common Name und Type aus Quelle kopieren (falls vorhanden)
    ' wsZiel.Cells(zielRow, 4).Value = wsQuelle.Cells(rowNum, ...).Value

    ' Beschreibung in Einzelbegriffe zerlegen
    Dim remarksExtra As String
    begriffe = ZerlegeBeschreibung(beschreibung, mappingDict, remarksExtra)

    ' Mappings für jeden Begriff finden
    Set gefundeneMappings = New Collection
    nichtGefunden = ""

    For i = LBound(begriffe) To UBound(begriffe)
        begriff = Trim(begriffe(i))
        If begriff <> "" Then
            If mappingDict.Exists(LCase(begriff)) Then
                ' Mapping gefunden
                mappingData = mappingDict(LCase(begriff))
                ' Speichern: Array(Begriff, Kategorie, Rang, Code, Zielgruppe)
                gefundeneMappings.Add Array(begriff, mappingData(0), mappingData(1), mappingData(2), mappingData(3))
            Else
                ' Nicht gefunden - zu Remarks hinzufügen
                If nichtGefunden = "" Then
                    nichtGefunden = begriff
                Else
                    nichtGefunden = nichtGefunden & ", " & begriff
                End If
            End If
        End If
    Next i

    ' Type basierend auf Primary Soil Kategorie setzen
    Dim typeWert As String
    typeWert = ""

    For i = 1 To gefundeneMappings.Count
        Dim currentMapping As Variant
        currentMapping = gefundeneMappings(i)

        ' currentMapping ist Array(Begriff, Kategorie, Rang, Code, Zielgruppe)
        If currentMapping(4) = "Primary Soil" Then ' Zielgruppe ist Index 4
            Dim kategorie As String
            kategorie = Trim(currentMapping(1)) ' Kategorie ist Index 1

            If LCase(kategorie) = "felsart" Then
                typeWert = "Rock"
            ElseIf LCase(kategorie) = "bodenart" Then
                typeWert = "Soil"
            End If

            Exit For ' Nur erste Primary Soil zählt
        End If
    Next i

    ' Type-Spalte schreiben (falls vorhanden)
    If typeWert <> "" And zielSpalten.Exists("Type") Then
        wsZiel.Cells(zielRow, zielSpalten("Type")).Value = typeWert
    End If

    ' Mappings nach Zielgruppe gruppieren und sortieren
    SchreibeMappingsInZiel gefundeneMappings, wsZiel, zielRow, zielSpalten

    ' Nicht gefundene Begriffe + Felsarten-Marker in Remarks schreiben
    If nichtGefunden <> "" Or remarksExtra <> "" Then
        If zielSpalten.Exists("Remarks") Then
            Dim remarksGesamt As String
            remarksGesamt = nichtGefunden

            ' Felsarten-Marker hinzufügen (falls vorhanden)
            If remarksExtra <> "" Then
                If remarksGesamt <> "" Then
                    remarksGesamt = remarksGesamt & "; " & remarksExtra
                Else
                    remarksGesamt = remarksExtra
                End If
            End If

            wsZiel.Cells(zielRow, zielSpalten("Remarks")).Value = remarksGesamt
        End If
    End If
End Sub

' Zerlegt die Beschreibung in Einzelbegriffe
Private Function ZerlegeBeschreibung(beschreibung As String, _
                                     mappingDict As Object, _
                                     ByRef remarksExtra As String) As String()
    Dim temp As String

    ' Schritt 0: Felsarten-Marker behandeln (VOR allen anderen Transformationen!)
    temp = BehandleFelsartenMarker(beschreibung, remarksExtra)

    ' Schritt 1: Auffüllung-Klammern behandeln
    temp = BehandleAuffuellungKlammern(temp)

    ' Schritt 2: Farb-Bindestriche behandeln
    temp = BehandleFarbBindestriche(temp, mappingDict)

    ' Schritt 3: Kornform-Bindestriche behandeln
    temp = BehandleKornformBindestriche(temp, mappingDict)

    ' Schritt 4: Standard-Trennzeichen
    temp = Replace(temp, Config.TRENNZEICHEN_BIS, ";")
    temp = Replace(temp, Config.TRENNZEICHEN_SLASH, ";")
    temp = Replace(temp, Config.TRENNZEICHEN_COMMA, ";")

    ' Schritt 5: Split
    ZerlegeBeschreibung = Split(temp, ";")
End Function

' Prüft ob ein Begriff eine Farbe ist
Private Function IstFarbe(begriff As String, mappingDict As Object) As Boolean
    ' Beim ersten Aufruf: Cache aus Mapping laden
    If m_FarbDict Is Nothing Then
        Set m_FarbDict = CreateObject("Scripting.Dictionary")
        m_FarbDict.CompareMode = 1

        ' Alle Einträge mit Kategorie="Farbe" sammeln
        Dim mappingKey As Variant
        For Each mappingKey In mappingDict.Keys
            If LCase(Trim(mappingDict(mappingKey)(0))) = "farbe" Then
                m_FarbDict.Add mappingKey, True
            End If
        Next mappingKey
    End If

    IstFarbe = m_FarbDict.Exists(LCase(Trim(begriff)))
End Function

' Prüft ob ein Begriff eine Kornform ist
Private Function IstKornform(begriff As String, mappingDict As Object) As Boolean
    ' Beim ersten Aufruf: Cache aus Mapping laden
    If m_KornformDict Is Nothing Then
        Set m_KornformDict = CreateObject("Scripting.Dictionary")
        m_KornformDict.CompareMode = 1

        ' Alle Einträge mit Kategorie="Kornform" sammeln
        Dim mappingKey As Variant
        For Each mappingKey In mappingDict.Keys
            If LCase(Trim(mappingDict(mappingKey)(0))) = "kornform" Then
                m_KornformDict.Add mappingKey, True
            End If
        Next mappingKey
    End If

    IstKornform = m_KornformDict.Exists(LCase(Trim(begriff)))
End Function

' Behandelt Bindestriche zwischen Kornformen
Private Function BehandleKornformBindestriche(text As String, mappingDict As Object) As String
    Dim result As String
    Dim bindestrichPos As Long
    Dim vorher As String, nachher As String

    result = text

    ' Alle Bindestriche durchgehen
    Do While InStr(result, "-") > 0
        bindestrichPos = InStr(result, "-")

        vorher = ExtrahiereWortVor(result, bindestrichPos)
        nachher = ExtrahiereWortNach(result, bindestrichPos)

        If vorher <> "" And nachher <> "" Then
            If IstKornform(vorher, mappingDict) And IstKornform(nachher, mappingDict) Then
                ' Beide sind Kornformen → Ersetze durch Semikolon
                result = Left(result, bindestrichPos - 1) & ";" & Mid(result, bindestrichPos + 1)
            Else
                ' Keine Kornformen → Platzhalter (Chr(1)) um Loop zu vermeiden
                result = Left(result, bindestrichPos - 1) & Chr(1) & Mid(result, bindestrichPos + 1)
            End If
        Else
            result = Left(result, bindestrichPos - 1) & Chr(1) & Mid(result, bindestrichPos + 1)
        End If
    Loop

    ' Platzhalter zurück in Bindestriche
    BehandleKornformBindestriche = Replace(result, Chr(1), "-")
End Function

' Behandelt Bindestriche zwischen Farben
Private Function BehandleFarbBindestriche(text As String, mappingDict As Object) As String
    Dim result As String
    Dim bindestrichPos As Long
    Dim vorher As String, nachher As String

    result = text

    ' Alle Bindestriche durchgehen
    Do While InStr(result, "-") > 0
        bindestrichPos = InStr(result, "-")

        vorher = ExtrahiereWortVor(result, bindestrichPos)
        nachher = ExtrahiereWortNach(result, bindestrichPos)

        If vorher <> "" And nachher <> "" Then
            If IstFarbe(vorher, mappingDict) And IstFarbe(nachher, mappingDict) Then
                ' Beide sind Farben → Ersetze durch Semikolon
                result = Left(result, bindestrichPos - 1) & ";" & Mid(result, bindestrichPos + 1)
            Else
                ' Keine Farben → Platzhalter (Chr(1)) um Loop zu vermeiden
                result = Left(result, bindestrichPos - 1) & Chr(1) & Mid(result, bindestrichPos + 1)
            End If
        Else
            result = Left(result, bindestrichPos - 1) & Chr(1) & Mid(result, bindestrichPos + 1)
        End If
    Loop

    ' Platzhalter zurück in Bindestriche
    BehandleFarbBindestriche = Replace(result, Chr(1), "-")
End Function

' Behandelt Klammern bei "Auffüllung"
Private Function BehandleAuffuellungKlammern(text As String) As String
    Dim result As String
    Dim klammerAufPos As Long
    Dim klammerZuPos As Long
    Dim vorher As String
    Dim klammerInhalt As String
    Dim nachher As String
    Dim suchpos As Long
    Dim gefunden As Boolean

    result = text
    suchpos = 1

    ' Durchlaufe alle Vorkommen von "Auffüllung" oder "Auffuellung" (case-insensitive)
    Do While suchpos <= Len(result)
        gefunden = False
        klammerAufPos = 0

        ' Suche nach "Auffuellung (" oder "Auffüllung (" (mit u/ü Varianten)
        Dim auffuellPos As Long
        auffuellPos = InStr(suchpos, result, "auffuellung (", vbTextCompare)

        If auffuellPos = 0 Then
            ' Versuche mit ü
            auffuellPos = InStr(suchpos, result, "auffüllung (", vbTextCompare)
        End If

        If auffuellPos > 0 Then
            ' "Auffüllung (" gefunden
            klammerAufPos = InStr(auffuellPos, result, "(")
            gefunden = True
        End If

        If Not gefunden Then
            Exit Do
        End If

        ' Finde die schließende Klammer ")"
        klammerZuPos = InStr(klammerAufPos + 1, result, ")")

        If klammerZuPos = 0 Then
            ' Keine schließende Klammer → überspringe
            suchpos = klammerAufPos + 1
        Else
            ' Extrahiere Teile
            vorher = Left(result, klammerAufPos - 2) ' Bis vor " ("
            klammerInhalt = Mid(result, klammerAufPos + 1, klammerZuPos - klammerAufPos - 1)
            nachher = Mid(result, klammerZuPos + 1)

            If Trim(klammerInhalt) = "" Then
                ' Leere Klammer: nur "Auffüllung" behalten
                result = vorher & nachher
            Else
                ' Transformation: "Auffüllung (Inhalt)" → "Auffüllung; Inhalt"
                result = vorher & "; " & klammerInhalt & nachher
            End If

            ' Suchposition aktualisieren
            suchpos = Len(vorher) + Len(klammerInhalt) + 3
        End If
    Loop

    BehandleAuffuellungKlammern = result
End Function

' Behandelt Felsarten-Marker (g=, h=, o=, etc.)
' Extrahiert alles ab dem ersten gefundenen Marker als Remarks
Private Function BehandleFelsartenMarker(text As String, ByRef remarksText As String) As String
    Dim markers As Variant
    Dim marker As Variant
    Dim pos As Long
    Dim result As String

    result = text
    remarksText = ""

    ' Marker-Liste aus Config holen
    markers = Config.GetFelsartenMarker()

    ' Durch alle Marker iterieren und ersten Treffer finden
    For Each marker In markers
        ' Case-insensitive Suche
        pos = InStr(1, result, Trim(marker), vbTextCompare)

        If pos > 0 Then
            ' Marker gefunden - alles ab hier ist Remarks
            remarksText = Trim(Mid(result, pos))
            ' Vor dem Marker ist der normale Text
            result = Trim(Left(result, pos - 1))
            Exit For ' Nur erster Marker wird behandelt
        End If
    Next marker

    BehandleFelsartenMarker = result
End Function

' Extrahiert das Wort vor einer Position
Private Function ExtrahiereWortVor(text As String, position As Long) As String
    If position <= 1 Then
        ExtrahiereWortVor = ""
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

    ExtrahiereWortVor = Trim(Mid(text, startPos, position - startPos))
End Function

' Extrahiert das Wort nach einer Position
Private Function ExtrahiereWortNach(text As String, position As Long) As String
    Dim textLen As Long
    textLen = Len(text)

    If position >= textLen Then
        ExtrahiereWortNach = ""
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

    ExtrahiereWortNach = Trim(Mid(text, position + 1, endPos - position))
End Function

' Schreibt die gefundenen Mappings ins Ziel-Sheet
Private Sub SchreibeMappingsInZiel(gefundeneMappings As Collection, _
                                   wsZiel As Worksheet, _
                                   zielRow As Long, _
                                   zielSpalten As Object)

    Dim gruppiert As Object ' Dictionary: Key = Zielgruppe, Value = Collection von Einträgen
    Dim mapping As Variant
    Dim zielgruppe As String
    Dim gruppenEintraege As Collection
    Dim sortiert() As Variant
    Dim i As Long, j As Long
    Dim spaltenName As String
    Dim spaltenNr As Long

    ' Gruppiere Mappings nach Zielgruppe
    Set gruppiert = CreateObject("Scripting.Dictionary")

    For Each mapping In gefundeneMappings
        zielgruppe = mapping(4) ' Zielgruppe ist Index 4

        If Not gruppiert.Exists(zielgruppe) Then
            Set gruppenEintraege = New Collection
            gruppiert.Add zielgruppe, gruppenEintraege
        Else
            Set gruppenEintraege = gruppiert(zielgruppe)
        End If

        ' Füge Mapping zu Gruppe hinzu
        gruppenEintraege.Add mapping
    Next mapping

    ' Für jede Zielgruppe: sortieren und in Spalten schreiben
    Dim gruppenKeys As Variant
    gruppenKeys = gruppiert.Keys

    For i = LBound(gruppenKeys) To UBound(gruppenKeys)
        zielgruppe = gruppenKeys(i)
        Set gruppenEintraege = gruppiert(zielgruppe)

        ' Einträge nach Rang sortieren
        sortiert = SortiereNachRang(gruppenEintraege)

        ' In Zielspalten schreiben
        SchreibeInZielgruppe wsZiel, zielRow, zielgruppe, sortiert, zielSpalten
    Next i
End Sub

' Sortiert eine Collection von Mappings nach Rang
Private Function SortiereNachRang(mappings As Collection) As Variant()
    Dim arr() As Variant
    Dim i As Long, j As Long
    Dim temp As Variant
    Dim swapped As Boolean

    ' Collection in Array kopieren
    ReDim arr(1 To mappings.Count)
    For i = 1 To mappings.Count
        arr(i) = mappings(i)
    Next i

    ' Bubble Sort nach Rang (Index 2)
    Do
        swapped = False
        For i = 1 To UBound(arr) - 1
            If arr(i)(2) > arr(i + 1)(2) Then ' Rang vergleichen
                ' Swap
                temp = arr(i)
                arr(i) = arr(i + 1)
                arr(i + 1) = temp
                swapped = True
            End If
        Next i
    Loop While swapped

    SortiereNachRang = arr
End Function

' Schreibt sortierte Mappings in die Zielspalten einer Zielgruppe
Private Sub SchreibeInZielgruppe(wsZiel As Worksheet, _
                                  zielRow As Long, _
                                  zielgruppe As String, _
                                  sortiert() As Variant, _
                                  zielSpalten As Object)

    Dim i As Long
    Dim spaltenName As String
    Dim spaltenNr As Long
    Dim code As String
    Dim zaehler As Long

    zaehler = 1

    ' Spezialbehandlung für Common Name (nur eine Spalte, keine Nummerierung)
    If zielgruppe = "Common Name" Then
        ' Nur das erste Element verwenden
        If UBound(sortiert) >= LBound(sortiert) Then
            code = sortiert(LBound(sortiert))(3) ' Code ist Index 3

            If zielSpalten.Exists("Common Name") Then
                spaltenNr = zielSpalten("Common Name")
                wsZiel.Cells(zielRow, spaltenNr).Value = code
            Else
                ' Spalte existiert nicht - Warnung
                Debug.Print "Warnung: Spalte 'Common Name' existiert nicht!"
            End If
        End If
    ' Spezialbehandlung für Secondary Soil (1a, 1b, 2a, 2b, ...)
    ElseIf zielgruppe = "Secondary Soil" Then
        For i = LBound(sortiert) To UBound(sortiert)
            code = sortiert(i)(3) ' Code ist Index 3

            ' Wechsel zwischen a und b
            If zaehler Mod 2 = 1 Then
                spaltenName = zielgruppe & " " & ((zaehler + 1) \ 2) & "a"
            Else
                spaltenName = zielgruppe & " " & ((zaehler + 1) \ 2) & "b"
            End If

            If zielSpalten.Exists(spaltenName) Then
                spaltenNr = zielSpalten(spaltenName)
                wsZiel.Cells(zielRow, spaltenNr).Value = code
            Else
                ' Spalte existiert nicht - erweitern oder Warnung
                Debug.Print "Warnung: Spalte '" & spaltenName & "' existiert nicht!"
            End If

            zaehler = zaehler + 1
        Next i
    Else
        ' Standard-Nummerierung: Zielgruppe 1, Zielgruppe 2, ...
        For i = LBound(sortiert) To UBound(sortiert)
            code = sortiert(i)(3) ' Code ist Index 3

            spaltenName = zielgruppe & " " & zaehler

            If zielSpalten.Exists(spaltenName) Then
                spaltenNr = zielSpalten(spaltenName)
                wsZiel.Cells(zielRow, spaltenNr).Value = code
            Else
                ' Spalte existiert nicht - erweitern oder Warnung
                Debug.Print "Warnung: Spalte '" & spaltenName & "' existiert nicht!"
            End If

            zaehler = zaehler + 1
        Next i
    End If
End Sub
