Attribute VB_Name = "Config"
Option Explicit

' ========================================
' Konfigurationsmodul für Bodenmapping
' ========================================

' Sheet-Namen
Public Const SHEET_QUELLE As String = "Quelle"
Public Const SHEET_MAPPING As String = "Mapping"
Public Const SHEET_ZIEL As String = "Ziel"

' Spalten-Indizes in Quelle-Sheet (anpassen nach Bedarf)
Public Const COL_QUELLE_LOCATION_ID As Long = 1  ' Spalte A: Location ID
Public Const COL_QUELLE_DEPTH_TOP As Long = 2    ' Spalte B: Depth Top
Public Const COL_QUELLE_DEPTH_BASE As Long = 3   ' Spalte C: Depth Base
Public Const COL_QUELLE_BESCHREIBUNG As Long = 4 ' Spalte D: Legend Code (die zu interpretierende Spalte)

' Spalten-Indizes in Mapping-Sheet
Public Const COL_MAPPING_BEGRIFF As Long = 1      ' Spalte A
Public Const COL_MAPPING_KATEGORIE As Long = 2    ' Spalte B
Public Const COL_MAPPING_RANG As Long = 3         ' Spalte C
Public Const COL_MAPPING_CODE As Long = 4         ' Spalte D
Public Const COL_MAPPING_ZIELGRUPPE As Long = 5   ' Spalte E

' Trennzeichen für Beschreibungen
Public Const TRENNZEICHEN_BIS As String = " bis "
Public Const TRENNZEICHEN_SLASH As String = "/"
Public Const TRENNZEICHEN_COMMA As String = ","
Public Const TRENNZEICHEN_INTERN As String = ";" ' Internes Trennzeichen nach Normalisierung

' Zielgruppen mit Sonderbehandlung
Public Const ZIELGRUPPE_SECONDARY_SOIL As String = "Secondary Soil"

' Marker für Felsarten/Gerölle (alles danach wird als Remarks behandelt)
' Format: Semikolon-getrennte Liste (z.B. "g=;h=;o=;x=")
Public Const FELSARTEN_MARKER As String = "g=;h=;o="

' ========================================
' Hilfsfunktionen für Konfiguration
' ========================================

' Gibt alle Zielgruppen zurück (für Validierung)
Public Function GetDefinedZielgruppen() As Collection
    Dim zielgruppen As New Collection

    ' Alle bekannten Zielgruppen hinzufügen
    On Error Resume Next
    zielgruppen.Add "Primary Soil"
    zielgruppen.Add "Secondary Soil"
    zielgruppen.Add "Consistency"
    zielgruppen.Add "Particle Angularity"
    zielgruppen.Add "Colour"
    zielgruppen.Add "Moisture"
    zielgruppen.Add "Classification"
    zielgruppen.Add "Carbonate Content"
    zielgruppen.Add "Weathering"
    On Error GoTo 0

    Set GetDefinedZielgruppen = zielgruppen
End Function

' Gibt die konfigurierten Felsarten-Marker als Array zurück
Public Function GetFelsartenMarker() As Variant
    GetFelsartenMarker = Split(FELSARTEN_MARKER, ";")
End Function

' Validiert die Mapping-Tabelle
Public Function ValidiereMappingTabelle(wsMapping As Worksheet) As String
    Dim lastRow As Long
    Dim i As Long
    Dim fehler As String
    Dim begriff As String, zielgruppe As String

    fehler = ""
    lastRow = wsMapping.Cells(wsMapping.Rows.Count, COL_MAPPING_BEGRIFF).End(xlUp).Row

    For i = 2 To lastRow
        begriff = Trim(wsMapping.Cells(i, COL_MAPPING_BEGRIFF).Value)
        zielgruppe = Trim(wsMapping.Cells(i, COL_MAPPING_ZIELGRUPPE).Value)

        ' Prüfe ob Begriff vorhanden
        If begriff = "" Then
            fehler = fehler & "Zeile " & i & ": Begriff fehlt" & vbCrLf
        End If

        ' Prüfe ob Zielgruppe vorhanden
        If zielgruppe = "" Then
            fehler = fehler & "Zeile " & i & ": Zielgruppe fehlt" & vbCrLf
        End If

        ' Prüfe ob Rang numerisch ist
        If Not IsNumeric(wsMapping.Cells(i, COL_MAPPING_RANG).Value) Then
            fehler = fehler & "Zeile " & i & ": Rang ist nicht numerisch" & vbCrLf
        End If

        ' Prüfe ob Code vorhanden
        If Trim(wsMapping.Cells(i, COL_MAPPING_CODE).Value) = "" Then
            fehler = fehler & "Zeile " & i & ": Code fehlt" & vbCrLf
        End If
    Next i

    ValidiereMappingTabelle = fehler
End Function

' Erstellt eine Beispiel-Mapping-Tabelle (für Testzwecke)
Public Sub ErstelleBeispielMapping(wsMapping As Worksheet)
    Dim i As Long

    ' Header
    wsMapping.Cells(1, 1).Value = "Begriff"
    wsMapping.Cells(1, 2).Value = "Kategorie"
    wsMapping.Cells(1, 3).Value = "Rang"
    wsMapping.Cells(1, 4).Value = "Code"
    wsMapping.Cells(1, 5).Value = "Zielgruppe"

    ' Beispieldaten
    i = 2

    ' Moisture (Feuchte)
    wsMapping.Cells(i, 1).Value = "trocken": wsMapping.Cells(i, 2).Value = "Feuchte"
    wsMapping.Cells(i, 3).Value = 1: wsMapping.Cells(i, 4).Value = "dr"
    wsMapping.Cells(i, 5).Value = "Moisture": i = i + 1

    wsMapping.Cells(i, 1).Value = "feucht": wsMapping.Cells(i, 2).Value = "Feuchte"
    wsMapping.Cells(i, 3).Value = 2: wsMapping.Cells(i, 4).Value = "mo"
    wsMapping.Cells(i, 5).Value = "Moisture": i = i + 1

    wsMapping.Cells(i, 1).Value = "nass": wsMapping.Cells(i, 2).Value = "Feuchte"
    wsMapping.Cells(i, 3).Value = 3: wsMapping.Cells(i, 4).Value = "we"
    wsMapping.Cells(i, 5).Value = "Moisture": i = i + 1

    ' Carbonate (Kalkgehalt)
    wsMapping.Cells(i, 1).Value = "nicht kalkhaltig": wsMapping.Cells(i, 2).Value = "Kalkgehalt"
    wsMapping.Cells(i, 3).Value = 1: wsMapping.Cells(i, 4).Value = "nc"
    wsMapping.Cells(i, 5).Value = "Carbonate Content": i = i + 1

    wsMapping.Cells(i, 1).Value = "kalkhaltig": wsMapping.Cells(i, 2).Value = "Kalkgehalt"
    wsMapping.Cells(i, 3).Value = 2: wsMapping.Cells(i, 4).Value = "ca"
    wsMapping.Cells(i, 5).Value = "Carbonate Content": i = i + 1

    wsMapping.Cells(i, 1).Value = "sehr kalkhaltig": wsMapping.Cells(i, 2).Value = "Kalkgehalt"
    wsMapping.Cells(i, 3).Value = 3: wsMapping.Cells(i, 4).Value = "hc"
    wsMapping.Cells(i, 5).Value = "Carbonate Content": i = i + 1

    ' Primary Soil
    wsMapping.Cells(i, 1).Value = "Sand": wsMapping.Cells(i, 2).Value = "Bodenart"
    wsMapping.Cells(i, 3).Value = 1: wsMapping.Cells(i, 4).Value = "S"
    wsMapping.Cells(i, 5).Value = "Primary Soil": i = i + 1

    wsMapping.Cells(i, 1).Value = "Ton": wsMapping.Cells(i, 2).Value = "Bodenart"
    wsMapping.Cells(i, 3).Value = 1: wsMapping.Cells(i, 4).Value = "T"
    wsMapping.Cells(i, 5).Value = "Primary Soil": i = i + 1

    wsMapping.Cells(i, 1).Value = "Kies": wsMapping.Cells(i, 2).Value = "Bodenart"
    wsMapping.Cells(i, 3).Value = 1: wsMapping.Cells(i, 4).Value = "G"
    wsMapping.Cells(i, 5).Value = "Primary Soil": i = i + 1

    ' Secondary Soil
    wsMapping.Cells(i, 1).Value = "sandig": wsMapping.Cells(i, 2).Value = "Beimengung"
    wsMapping.Cells(i, 3).Value = 1: wsMapping.Cells(i, 4).Value = "s"
    wsMapping.Cells(i, 5).Value = "Secondary Soil": i = i + 1

    wsMapping.Cells(i, 1).Value = "tonig": wsMapping.Cells(i, 2).Value = "Beimengung"
    wsMapping.Cells(i, 3).Value = 2: wsMapping.Cells(i, 4).Value = "t"
    wsMapping.Cells(i, 5).Value = "Secondary Soil": i = i + 1

    wsMapping.Cells(i, 1).Value = "kiesig": wsMapping.Cells(i, 2).Value = "Beimengung"
    wsMapping.Cells(i, 3).Value = 3: wsMapping.Cells(i, 4).Value = "g"
    wsMapping.Cells(i, 5).Value = "Secondary Soil": i = i + 1

    ' Formatierung
    With wsMapping.Rows(1)
        .Font.Bold = True
        .Interior.Color = RGB(200, 200, 200)
    End With

    wsMapping.Columns.AutoFit

    MsgBox "Beispiel-Mapping wurde erstellt!", vbInformation
End Sub

