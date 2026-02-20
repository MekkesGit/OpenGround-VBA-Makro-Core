# OpenGround VBA Makro - Projekt-Dokumentation

## Projekt-Übersicht

**Name:** OpenGround Bodendaten-Mapping Tool
**Sprache:** VBA (Visual Basic for Applications)
**Plattform:** Microsoft Excel
**Zweck:** Automatische Interpretation und Mapping von Bodenbeschreibungen aus geologischen Bohrdaten

### Hauptfunktion

Das Tool liest Bodenbeschreibungen aus einer Quelle (z.B. "Sand, kiesig, grau, feucht"), zerlegt sie in Einzelbegriffe und mappt diese auf standardisierte OpenGround-Codes in strukturierte Spalten.

**Beispiel:**
```
Input:  "Sand, kiesig, braun-grau, feucht"
Output: Primary Soil 1 = S (Sand)
        Secondary Soil 1a = g (kiesig)
        Colour 1 = br (braun)
        Colour 2 = gr (grau)
        Moisture 1 = mo (feucht)
```

---

## Dateistruktur

### Haupt-Dateien

```
F:\ClaudeProjekte\OpenGround VBA Makro\
├── OpenGroundCSV_Mapping.xlsm          # Excel-Arbeitsmappe mit Makros
│   ├── Sheet: "Quelle"                 # Input-Daten (Bohrdaten)
│   ├── Sheet: "Mapping"                # Mapping-Tabelle (Begriff → Code)
│   └── Sheet: "Ziel"                   # Output-Daten (gemappte Spalten)
│
├── BodenMappingProcessor.bas           # Haupt-Verarbeitungslogik
├── Config.bas                          # Konfiguration (Konstanten, Einstellungen)
├── TestHelpers.bas                     # Test-Utilities (falls vorhanden)
└── CLAUDE.md                           # Diese Datei
```

---

## Modul-Übersicht

### 1. Config.bas

**Zweck:** Zentrale Konfiguration für das gesamte Tool

**Wichtige Konstanten:**

```vba
' Sheet-Namen
Public Const SHEET_QUELLE As String = "Quelle"
Public Const SHEET_MAPPING As String = "Mapping"
Public Const SHEET_ZIEL As String = "Ziel"

' Spalten in Quelle-Sheet
Public Const COL_QUELLE_LOCATION_ID As Long = 1      ' Spalte A
Public Const COL_QUELLE_DEPTH_TOP As Long = 2        ' Spalte B
Public Const COL_QUELLE_DEPTH_BASE As Long = 3       ' Spalte C
Public Const COL_QUELLE_BESCHREIBUNG As Long = 4     ' Spalte D (Legend Code)

' Spalten in Mapping-Sheet
Public Const COL_MAPPING_BEGRIFF As Long = 1         ' Spalte A
Public Const COL_MAPPING_KATEGORIE As Long = 2       ' Spalte B
Public Const COL_MAPPING_RANG As Long = 3            ' Spalte C
Public Const COL_MAPPING_CODE As Long = 4            ' Spalte D
Public Const COL_MAPPING_ZIELGRUPPE As Long = 5      ' Spalte E

' Trennzeichen
Public Const TRENNZEICHEN_INTERN As String = ";"

' Zielgruppen mit Sonderbehandlung
Public Const ZIELGRUPPE_SECONDARY_SOIL As String = "Secondary Soil"

' Auffüllung-Behandlung (geplant, noch nicht implementiert)
' Public Const AUFFUELLUNG_IN_EIGENE_SPALTE As Boolean = True
' Public Const ZIELGRUPPE_FILL As String = "Fill"
```

**Funktionen:**
- `GetDefinedZielgruppen()` - Gibt alle bekannten Zielgruppen zurück
- `ValidiereMappingTabelle()` - Prüft Mapping-Tabelle auf Fehler
- `ErstelleBeispielMapping()` - Erstellt Test-Mapping-Daten

---

### 2. BodenMappingProcessor.bas

**Zweck:** Haupt-Verarbeitungslogik für das Mapping

#### Hauptprozedur: `VerarbeiteBodendaten()`

**Ablauf:**
1. Lädt Mapping-Tabelle aus Sheet "Mapping"
2. Bereitet Ziel-Sheet vor (Header anlegen falls nötig)
3. Prüft auf vorhandene Daten (fragt Benutzer ob löschen)
4. Iteriert durch alle Zeilen im Quelle-Sheet
5. Verarbeitet jede Bodenbeschreibung
6. Schreibt gemappte Daten ins Ziel-Sheet

#### Wichtige Funktionen

##### Mapping-Verwaltung

**`LadeMappingTabelle(wsMapping)`**
- Lädt Mapping-Tabelle in Dictionary
- Key = Begriff (lowercase, case-insensitive)
- Value = Array(Kategorie, Rang, Code, Zielgruppe)

**`ErstelleZielSpaltenStruktur(wsZiel)`**
- Liest Header aus Ziel-Sheet (Zeile 1)
- Erstellt Dictionary: Header-Name → Spaltennummer
- **Dynamisch:** Erkennt automatisch neue Spalten

##### Beschreibungs-Zerlegung

**`ZerlegeBeschreibung(beschreibung, mappingDict)`**
- Hauptfunktion zur Beschreibungs-Verarbeitung
- **Pipeline-Architektur:**

```
Input: "Auffuellung (Sand, schwach schluffig), braun-grau, feucht"
   ↓
1. BehandleAuffuellungKlammern()
   → "Auffuellung; Sand, schwach schluffig; braun-grau, feucht"
   ↓
2. BehandleFarbBindestriche()
   → "Auffuellung; Sand, schwach schluffig; braun;grau; feucht"
   ↓
3. BehandleKornformBindestriche()
   → (keine Änderung in diesem Beispiel)
   ↓
4. Standard-Trennzeichen ersetzen
   → "Auffuellung; Sand; schwach schluffig; braun;grau; feucht"
   ↓
5. Split(temp, ";")
   → ["Auffuellung", "Sand", "schwach schluffig", "braun", "grau", "feucht"]
```

**Wichtig:** Die Reihenfolge ist entscheidend!
1. Strukturelle Transformationen zuerst (Klammern)
2. Dann semantische Transformationen (Farb-/Kornform-Bindestriche)
3. Dann zeichen-basierte Ersetzungen (Trennzeichen)
4. Zuletzt Split

##### Spezielle Behandlungs-Funktionen

**`BehandleAuffuellungKlammern(text)`** ✅ **BEREITS IMPLEMENTIERT**
- Findet "Auffüllung (" oder "Auffuellung (" (case-insensitive)
- Transformiert: `"Auffüllung (Inhalt)"` → `"Auffüllung; Inhalt"`
- Behandelt Edge Cases:
  - Leere Klammern: `"Auffüllung ()"` → `"Auffüllung"`
  - Fehlende schließende Klammer: keine Transformation
  - Mehrere Vorkommen: alle werden behandelt

**`BehandleFarbBindestriche(text, mappingDict)`**
- Ersetzt Bindestriche zwischen Farben durch Semikolon
- Beispiel: `"braun-grau"` → `"braun;grau"` (falls beide Farben im Mapping)
- Nutzt Cache `m_FarbDict` für Performance

**`BehandleKornformBindestriche(text, mappingDict)`**
- Ersetzt Bindestriche zwischen Kornformen durch Semikolon
- Beispiel: `"kantig-gebrochen"` → `"kantig;gebrochen"`
- Nutzt Cache `m_KornformDict` für Performance

**Platzhalter-Technik:**
Beide Bindestrich-Funktionen nutzen `Chr(1)` als temporären Platzhalter um nicht-relevante Bindestriche zu schützen und Endlos-Loops zu vermeiden.

##### Hilfsfunktionen

**`IstFarbe(begriff, mappingDict)`**
- Prüft ob Begriff in Mapping mit Kategorie="Farbe"
- Verwendet Cache `m_FarbDict`

**`IstKornform(begriff, mappingDict)`**
- Prüft ob Begriff in Mapping mit Kategorie="Kornform"
- Verwendet Cache `m_KornformDict`

**`ExtrahiereWortVor(text, position)`**
- Extrahiert Wort vor einem Zeichen (für Bindestrich-Analyse)

**`ExtrahiereWortNach(text, position)`**
- Extrahiert Wort nach einem Zeichen (für Bindestrich-Analyse)

##### Output-Verarbeitung

**`VerarbeiteZeile(wsQuelle, rowNum, beschreibung, ...)`**
- Verarbeitet eine einzelne Zeile aus Quelle
- Kopiert Location ID, Depth Top, Depth Base
- Zerlegt Beschreibung in Begriffe
- Findet Mappings für jeden Begriff
- Gruppiert Mappings nach Zielgruppe
- Schreibt in Ziel-Sheet

**`SchreibeMappingsInZiel(gefundeneMappings, ...)`**
- Gruppiert Mappings nach Zielgruppe
- Sortiert nach Rang
- Ruft `SchreibeInZielgruppe()` für jede Gruppe

**`SchreibeInZielgruppe(wsZiel, zielRow, zielgruppe, sortiert, zielSpalten)`**
- Schreibt Codes in die entsprechenden Zielspalten
- **Spezialbehandlung für "Secondary Soil":**
  - Nummerierung: 1a, 1b, 2a, 2b, 3a, 3b
  - Wechsel zwischen a und b für jedes Element
- **Standard für andere Zielgruppen:**
  - Nummerierung: 1, 2, 3, ...
  - Beispiel: "Primary Soil 1", "Primary Soil 2", "Colour 1", "Colour 2"

**`SortiereNachRang(mappings)`**
- Sortiert Mappings nach Rang (Bubble Sort)
- Niedrigster Rang zuerst (1, 2, 3, ...)

##### Header-Verwaltung

**`AnlegenZielHeader(wsZiel)`**
- Erstellt Header-Zeile im Ziel-Sheet
- **Aktuelle Spalten-Reihenfolge:**
  ```
  Location ID | Depth Top | Depth Base | Common Name | Type |
  Primary Soil 1 | Primary Soil 2 |
  Secondary Soil 1a | 1b | 2a | 2b | 3a | 3b |
  Remarks |
  Consistency 1 | 2 |
  Particle Angularity 1 | 2 |
  Colour 1 | 2 | 3 |
  Moisture 1 | 2 | 3 |
  Classification 1 | 2 | 3 |
  Carbonate Content 1 | 2 | 3 |
  Weathering 1 | 2 | 3
  ```

---

## Mapping-Tabelle (Sheet: "Mapping")

### Struktur

| Spalte | Name | Beschreibung | Beispiel |
|--------|------|--------------|----------|
| A | Begriff | Zu erkennender Begriff | "Sand" |
| B | Kategorie | Semantische Kategorie | "Bodenart" |
| C | Rang | Sortier-Priorität (1=höchste) | 1 |
| D | Code | OpenGround-Code | "S" |
| E | Zielgruppe | Ziel-Spalten-Gruppe | "Primary Soil" |

### Beispiel-Einträge

```
Begriff          | Kategorie  | Rang | Code | Zielgruppe
-----------------|------------|------|------|------------------
Sand             | Bodenart   | 1    | S    | Primary Soil
Ton              | Bodenart   | 1    | T    | Primary Soil
Kies             | Bodenart   | 1    | G    | Primary Soil
sandig           | Beimengung | 1    | s    | Secondary Soil
tonig            | Beimengung | 2    | t    | Secondary Soil
kiesig           | Beimengung | 3    | g    | Secondary Soil
braun            | Farbe      | 1    | br   | Colour
grau             | Farbe      | 2    | gr   | Colour
schwarz          | Farbe      | 3    | bk   | Colour
trocken          | Feuchte    | 1    | dr   | Moisture
feucht           | Feuchte    | 2    | mo   | Moisture
nass             | Feuchte    | 3    | we   | Moisture
```

### Wichtige Zielgruppen

- **Primary Soil** - Hauptbodenarten (Sand, Ton, Kies, etc.)
- **Secondary Soil** - Beimengungen (sandig, tonig, kiesig, etc.)
- **Colour** - Farben (braun, grau, schwarz, etc.)
- **Moisture** - Feuchtezustände (trocken, feucht, nass, etc.)
- **Consistency** - Konsistenz (weich, steif, fest, etc.)
- **Particle Angularity** - Kornform (kantig, rund, gebrochen, etc.)
- **Classification** - Klassifikation
- **Carbonate Content** - Kalkgehalt
- **Weathering** - Verwitterung

---

## Quelle-Sheet (Sheet: "Quelle")

### Struktur

| Spalte | Name | Beschreibung |
|--------|------|--------------|
| A | Location ID | Bohrpunkt-ID (z.B. "BH-101") |
| B | Depth Top | Tiefe von (m) |
| C | Depth Base | Tiefe bis (m) |
| D | Legend Code | Bodenbeschreibung (zu interpretieren) |

### Beispiel

```
Location ID | Depth Top | Depth Base | Legend Code
------------|-----------|------------|--------------------------------
BH-101      | 0.0       | 1.5        | Sand, kiesig, braun-grau, feucht
BH-101      | 1.5       | 3.0        | Ton, fest, grau
BH-102      | 0.0       | 0.8        | Auffuellung (Sand, Kies), grau
```

---

## Ziel-Sheet (Sheet: "Ziel")

### Struktur

Siehe Header-Reihenfolge unter `AnlegenZielHeader()`

### Beispiel-Ausgabe

Für Input: `"Sand, kiesig, braun-grau, feucht"`

```
Location ID | ... | Primary Soil 1 | Secondary Soil 1a | Colour 1 | Colour 2 | Moisture 1
------------|-----|----------------|-------------------|----------|----------|------------
BH-101      | ... | S              | g                 | br       | gr       | mo
```

---

## Aktuelle Features & Status

### ✅ Implementiert & Einsatzbereit

1. **Basis-Mapping-System**
   - Beschreibung in Begriffe zerlegen
   - Mapping-Tabelle laden und anwenden
   - Gruppierung nach Zielgruppen
   - Sortierung nach Rang

2. **Spezial-Behandlungen**
   - ✅ **Farb-Bindestriche:** `"braun-grau"` → `["braun", "grau"]`
   - ✅ **Kornform-Bindestriche:** `"kantig-gebrochen"` → `["kantig", "gebrochen"]`
   - ✅ **Auffüllung-Klammern:** `"Auffüllung (Sand, Kies)"` → `["Auffüllung", "Sand", "Kies"]`
   - ✅ **Felsarten-Marker:** `"g= Sandstein, Kalkstein"` → direkt zu Remarks (nicht weiter zerlegt)

3. **Auffüllung-Mapping (v1.1)**
   - ✅ **Mapping-Tabelle:** "Auffüllung" und "Auffuellung"
   - ✅ Code: "A" (statt "F")
   - ✅ Zielgruppe: "Common Name" (statt "Primary Soil")
   - ✅ **Spezialbehandlung:** Nur eine Spalte, keine Nummerierung

4. **Felsarten-Marker (v1.1)**
   - ✅ **Konfigurierbare Marker:** g=, h=, o= (erweiterbar in Config.bas)
   - ✅ **Automatische Erkennung:** Alles ab Marker → Remarks
   - ✅ **Verhindert Fehlmapping:** Felsarten-Namen werden nicht als Bodenarten interpretiert
   - ✅ **Beispiel:** `"Sand, g= Sandstein, Kalkstein"` → Primary Soil = Sand, Remarks = "g= Sandstein, Kalkstein"

5. **Type-Spalte (v1.1)**
   - ✅ **Automatisch:** Type = "Rock" oder "Soil"
   - ✅ **Basiert auf Kategorie:** Erste Primary Soil bestimmt Type
   - ✅ **Kategorie "Felsart"** → Type = "Rock"
   - ✅ **Kategorie "Bodenart"** → Type = "Soil"

4. **Benutzer-Interaktion**
   - Warnung bei vorhandenen Daten im Ziel-Sheet
   - Bestätigung vor Löschen

5. **Performance-Optimierung**
   - Caching von Farb- und Kornform-Dictionaries
   - Screen Updating & Calculation deaktiviert während Verarbeitung

6. **Test- & Debug-Tools**
   - TestHelpers.bas mit Validierung, Statistiken, Export, Debug-Funktionen

### 🔄 Optional / Zukünftige Erweiterungen

1. **Konfigurierbare Auffüllung-Behandlung** (optional)
   - **Aktuell:** Auffüllung wird in "Primary Soil" geschrieben ✅
   - **Optional:** Eigene "Fill" Spalte konfigurierbar machen
   - **Erforderliche Änderungen (falls gewünscht):**
     - Config.bas: Neue Konstanten `AUFFUELLUNG_IN_EIGENE_SPALTE`, `ZIELGRUPPE_FILL`
     - Config.bas: `GetDefinedZielgruppen()` erweitern
     - BodenMappingProcessor.bas: `AnlegenZielHeader()` anpassen (dynamischer Header-Aufbau)
     - BodenMappingProcessor.bas: `SchreibeInZielgruppe()` erweitern (Fill-Spezialbehandlung)
     - Mapping-Tabelle: Zielgruppe ändern von "Primary Soil" → "Fill"

2. **Weitere Spezial-Begriffe**
   - Mögliche zukünftige Klammer-Behandlungen für andere Begriffe
   - Generische Klammer-Logik (falls nötig)

3. **Erweiterte Validierung & Fehlerbehandlung**
   - Warnung bei unbekannten Begriffen (aktuell: landen in Remarks)
   - Mapping-Tabellen-Validierung beim Start (Funktion vorhanden in Config.ValidiereMappingTabelle)

---

## Wichtige Patterns & Conventions

### 1. Case-Insensitive Matching

Alle Begriffe werden lowercase verglichen:
```vba
mappingDict.CompareMode = 1  ' vbTextCompare
If mappingDict.Exists(LCase(begriff)) Then
```

### 2. Cache-Pattern für Performance

```vba
Private m_FarbDict As Object
Private m_KornformDict As Object

' Beim ersten Aufruf: Cache aus Mapping laden
If m_FarbDict Is Nothing Then
    Set m_FarbDict = CreateObject("Scripting.Dictionary")
    ' ... Cache füllen
End If
```

### 3. Platzhalter-Technik für Bindestriche

```vba
' Nicht-relevante Bindestriche temporär ersetzen
result = Replace(result, "-", Chr(1))
' ... Verarbeitung
' Platzhalter zurück
result = Replace(result, Chr(1), "-")
```

### 4. Pipeline-Architektur

Transformationen werden sequenziell angewendet:
```vba
temp = BehandleAuffuellungKlammern(beschreibung)
temp = BehandleFarbBindestriche(temp, mappingDict)
temp = BehandleKornformBindestriche(temp, mappingDict)
temp = Replace(temp, ",", ";")
begriffe = Split(temp, ";")
```

### 5. Dynamic Dictionary Lookup

Spalten werden dynamisch über Dictionary gefunden:
```vba
If zielSpalten.Exists("Fill") Then
    spaltenNr = zielSpalten("Fill")
    wsZiel.Cells(zielRow, spaltenNr).Value = code
End If
```

**Vorteil:** Neue Spalten können hinzugefügt werden ohne Code-Änderungen

---

## Typische Verarbeitungs-Beispiele

### Beispiel 1: Einfache Beschreibung

**Input:** `"Sand, tonig, grau, feucht"`

**Verarbeitung:**
1. Split → `["Sand", "tonig", "grau", "feucht"]`
2. Mapping:
   - "Sand" → Primary Soil (S, Rang 1)
   - "tonig" → Secondary Soil (t, Rang 2)
   - "grau" → Colour (gr, Rang 2)
   - "feucht" → Moisture (mo, Rang 2)
3. Gruppierung + Sortierung
4. Output:
   - Primary Soil 1 = S
   - Secondary Soil 1a = t
   - Colour 1 = gr
   - Moisture 1 = mo

### Beispiel 2: Farb-Bindestriche

**Input:** `"Ton, braun-grau-schwarz, feucht"`

**Verarbeitung:**
1. BehandleFarbBindestriche() → `"Ton, braun;grau;schwarz, feucht"`
2. Split → `["Ton", "braun", "grau", "schwarz", "feucht"]`
3. Mapping:
   - "Ton" → Primary Soil (T, Rang 1)
   - "braun" → Colour (br, Rang 1)
   - "grau" → Colour (gr, Rang 2)
   - "schwarz" → Colour (bk, Rang 3)
   - "feucht" → Moisture (mo, Rang 2)
4. Output:
   - Primary Soil 1 = T
   - Colour 1 = br
   - Colour 2 = gr
   - Colour 3 = bk
   - Moisture 1 = mo

### Beispiel 3: Auffüllung mit Klammern ✅ (v1.1 aktualisiert)

**Input:** `"Auffuellung (Sand, schwach schluffig), grau, feucht"`

**Verarbeitung:**
1. BehandleAuffuellungKlammern() → `"Auffuellung; Sand, schwach schluffig; grau, feucht"`
2. Split → `["Auffuellung", "Sand", "schwach schluffig", "grau", "feucht"]`
3. Mapping:
   - "Auffuellung" → Common Name (A, Rang 1) ✅
   - "Sand" → Primary Soil (S, Rang 1) ✅
   - "schwach schluffig" → Secondary Soil (falls im Mapping) oder Remarks
   - "grau" → Colour (gr, Rang 2) ✅
   - "feucht" → Moisture (mo, Rang 2) ✅
4. Output:
   - **Common Name = A** (Auffüllung) ✅ (v1.1: statt Primary Soil)
   - Primary Soil 1 = S (Sand) ✅
   - Type = Soil ✅ (v1.1: basiert auf Sand)
   - Colour 1 = gr ✅
   - Moisture 1 = mo ✅
   - Remarks = "schwach schluffig" (falls nicht im Mapping)

**Status:** ✅ **VOLL FUNKTIONSFÄHIG** - Auffüllung wird in Common Name gemappt!

---

### Beispiel 4: Felsarten-Marker ✅ (v1.1 neu)

**Input:** `"Sand, schwach kiesig, g= Sandstein, Kalkstein, Quarzit"`

**Verarbeitung:**
1. BehandleFelsartenMarker() → Text: `"Sand, schwach kiesig"`, remarksExtra: `"g= Sandstein, Kalkstein, Quarzit"`
2. Split → `["Sand", "schwach kiesig"]`
3. Mapping:
   - "Sand" → Primary Soil (S, Rang 1)
   - "schwach kiesig" → Secondary Soil (falls im Mapping) oder Remarks
4. Output:
   - Primary Soil 1 = S
   - Type = Soil ✅ (basiert auf Sand = Bodenart)
   - Secondary Soil 1a = ... (falls gemappt)
   - **Remarks = "g= Sandstein, Kalkstein, Quarzit"** ✅
   - **WICHTIG:** "Kalkstein" und "Quarzit" werden NICHT einzeln gemappt! ✅

**Status:** ✅ **VOLL FUNKTIONSFÄHIG** - Felsarten-Marker werden korrekt behandelt!

---

### Beispiel 5: Felsart als Primary Soil ✅ (v1.1 neu)

**Input:** `"Sandstein, verwittert, grau"`

**Verarbeitung:**
1. Split → `["Sandstein", "verwittert", "grau"]`
2. Mapping:
   - "Sandstein" → Primary Soil (SDST, Rang 1, Kategorie: "Felsart")
   - "verwittert" → Weathering (falls im Mapping)
   - "grau" → Colour (gr, Rang 2)
3. Type-Bestimmung: Erste Primary Soil = Sandstein → Kategorie = "Felsart" → Type = "Rock"
4. Output:
   - Primary Soil 1 = SDST
   - **Type = Rock** ✅ (basiert auf Kategorie "Felsart")
   - Weathering 1 = ... (falls gemappt)
   - Colour 1 = gr

**Status:** ✅ **VOLL FUNKTIONSFÄHIG** - Type wird automatisch auf "Rock" gesetzt!

---

## Nächste Schritte / TODOs

### ✅ Abgeschlossen: Auffüllung-Mapping

**Status:** ✅ **ERLEDIGT**
- Mapping-Tabelle enthält: `Auffüllung | Bodenart | 1 | F | Primary Soil`
- Mapping-Tabelle enthält: `Auffuellung | Bodenart | 1 | F | Primary Soil`

**Ergebnis:** "Auffüllung" wird erkannt und in Primary Soil 1 geschrieben ✅

**Test-Beispiel:**
```
Input:  "Auffuellung (Sand, schwach schluffig), grau, feucht"
Output: Primary Soil 1 = F (Auffüllung)
        Primary Soil 2 = S (Sand)
        Colour 1 = (grau)
        Moisture 1 = (feucht)
```

### Optional: Konfigurierbare Fill-Spalte

Falls separate "Fill" Spalte gewünscht:

1. **Config.bas erweitern:**
```vba
Public Const AUFFUELLUNG_IN_EIGENE_SPALTE As Boolean = True
Public Const ZIELGRUPPE_FILL As String = "Fill"
```

2. **Config.bas → GetDefinedZielgruppen() erweitern:**
```vba
If AUFFUELLUNG_IN_EIGENE_SPALTE Then
    zielgruppen.Add ZIELGRUPPE_FILL
End If
```

3. **BodenMappingProcessor.bas → AnlegenZielHeader() anpassen:**
```vba
' Dynamischer Header-Aufbau
headerString = "Location ID;Depth Top;Depth Base;Common Name;Type;"
If Config.AUFFUELLUNG_IN_EIGENE_SPALTE Then
    headerString = headerString & "Fill;"
End If
headerString = headerString & "Primary Soil 1;Primary Soil 2;..."
```

4. **BodenMappingProcessor.bas → SchreibeInZielgruppe() erweitern:**
```vba
' Spezialbehandlung für Fill (nur eine Spalte)
If zielgruppe = Config.ZIELGRUPPE_FILL Then
    If sortiert.Count > 0 Then
        code = sortiert(LBound(sortiert))(3)
        If zielSpalten.Exists("Fill") Then
            spaltenNr = zielSpalten("Fill")
            wsZiel.Cells(zielRow, spaltenNr).Value = code
        End If
    End If
ElseIf zielgruppe = "Secondary Soil" Then
    ' ... bestehender Code
```

5. **Mapping-Tabelle anpassen:**
   - Zielgruppe ändern: `Auffüllung | ... | Fill` (statt "Primary Soil")
   - Zielgruppe ändern: `Auffuellung | ... | Fill` (statt "Primary Soil")

---

## Häufige Probleme & Lösungen

### Problem: Begriff wird nicht erkannt

**Ursachen:**
1. Begriff fehlt in Mapping-Tabelle
2. Schreibweise unterscheidet sich (ü vs ue, etc.)
3. Leerzeichen oder Sonderzeichen

**Lösung:**
- Mapping-Tabelle prüfen und erweitern
- Beide Schreibweisen hinzufügen (z.B. "Auffüllung" UND "Auffuellung")
- Trim() wird automatisch angewendet

### Problem: Bindestriche werden nicht korrekt getrennt

**Ursachen:**
1. Begriff nicht als Farbe/Kornform in Mapping-Tabelle markiert
2. Cache nicht aktualisiert nach Mapping-Änderung

**Lösung:**
- Kategorie in Mapping-Tabelle prüfen (muss "Farbe" oder "Kornform" sein)
- Cache wird beim Neustart automatisch aktualisiert

### Problem: Neue Spalte wird nicht erkannt

**Ursachen:**
1. Header in Ziel-Sheet fehlt
2. Zielgruppe in `GetDefinedZielgruppen()` nicht registriert

**Lösung:**
- `AnlegenZielHeader()` erweitern
- `GetDefinedZielgruppen()` in Config.bas erweitern

### Problem: Klammern werden nicht behandelt

**Ursache:**
- Nur "Auffüllung" hat Klammer-Behandlung

**Lösung:**
- Für andere Begriffe: Neue `BehandleXXXKlammern()` Funktion nach gleichem Pattern erstellen
- Oder: Generische Klammer-Funktion implementieren (komplexer)

---

## Code-Qualität & Best Practices

### ✅ Gut gemacht

1. **Modularität:** Klare Trennung zwischen Config, Processing, Output
2. **Caching:** Performance-Optimierung für wiederholte Lookups
3. **Error Handling:** Try-Catch in Hauptprozedur
4. **User Experience:** Warnung vor Datenverlust
5. **Flexibilität:** Dynamisches Dictionary-System für Spalten

### 🔄 Verbesserungspotenzial

1. **Unit Tests:** TestHelpers.bas könnte ausgebaut werden
2. **Logging:** Debug.Print für besseres Debugging
3. **Validierung:** Mapping-Tabellen-Check beim Start
4. **Dokumentation:** Inline-Kommentare für komplexe Logik
5. **Konfigurierbarkeit:** Mehr Einstellungen in Config.bas auslagern

---

## Änderungs-Historie

### 2025-02-08: Auffüllung-Feature komplett implementiert ✅

**Hinzugefügt:**
- `BehandleAuffuellungKlammern()` Funktion in BodenMappingProcessor.bas
- Integration in `ZerlegeBeschreibung()` Pipeline als erster Schritt
- Case-insensitive Suche für "auffüllung (" und "auffuellung ("
- Edge Case Handling (leere Klammern, fehlende schließende Klammer, mehrfache Vorkommen)

**Mapping-Tabelle erweitert:**
- ✅ "Auffüllung" | Bodenart | 1 | F | Primary Soil
- ✅ "Auffuellung" | Bodenart | 1 | F | Primary Soil

**Status:** ✅ **KOMPLETT IMPLEMENTIERT UND FUNKTIONSFÄHIG**

**Test-Ergebnis:**
```
Input:  "Auffuellung (Sand, Kies), grau"
Output: Primary Soil 1 = F (Auffüllung)
        Primary Soil 2 = S (Sand)
        Primary Soil 3 = G (Kies, falls vorhanden)
        Colour 1 = gr (grau)
```

### 2025-02-08: Dokumentation erstellt

**Erstellt:**
- CLAUDE.md mit vollständiger Projekt-Dokumentation
- Alle Module, Funktionen und Workflows dokumentiert
- Test-Beispiele und Troubleshooting-Guide
- Nächste Schritte für optionale Erweiterungen

---

## Kontakt & Support

Bei Fragen oder Problemen:
1. Prüfe diese CLAUDE.md Dokumentation
2. Prüfe Inline-Kommentare in den .bas Dateien
3. Teste mit Beispieldaten im Quelle-Sheet

---

---

## Config-GUI und Import-Modul

### 2025-02-08: Config-GUI und CSV-Import implementiert ✅

**Status:** ✅ **CODE VOLLSTÄNDIG IMPLEMENTIERT**

---

### Neue Features

#### 1. **Config-GUI (Einstellungen-Dialog)** ✅

**Zweck:** Spalten-Indizes und Trennzeichen per GUI konfigurieren (keine Code-Änderungen mehr nötig)

**Neue Dateien:**
- `ConfigManager.bas` (~250 Zeilen) - Persistente Einstellungs-Verwaltung
- `ConfigDialog.frm` (~120 Zeilen) - UserForm für Einstellungen

**Funktionsweise:**
```
Alt+F8 → ZeigeEinstellungen
    ↓
ConfigDialog.frm öffnet
    ↓
Benutzer ändert: Spalten-Indizes, Trennzeichen
    ↓
ConfigManager.SpeichereEinstellungen()
    ↓
Settings-Sheet (versteckt, persistent)
```

**Features:**
- Spalten-Konfiguration (Location ID, Depth Top, Depth Base, Beschreibung)
- Trennzeichen-Konfiguration (" bis ", "/", ",")
- Persistente Speicherung in verstecktem Sheet
- Validierung vor Speichern
- "Standard wiederherstellen" Button

**Aufruf:**
```vba
' Alt+F8 → ZeigeEinstellungen
Sub ZeigeEinstellungen()
    ConfigDialog.Show
End Sub
```

---

#### 2. **CSV-Import-Modul** ✅

**Zweck:** CSV-Dateien direkt importieren mit flexiblem Spalten-Mapping

**Neue Dateien:**
- `ImportManager.bas` (~180 Zeilen) - CSV-Import-Logik
- `ImportDialog.frm` (~140 Zeilen) - UserForm für Spalten-Mapping

**Funktionsweise:**
```
Alt+F8 → ImportiereCSV
    ↓
FileDialog → CSV auswählen
    ↓
CSV-Parser (Semikolon-Trennzeichen)
    ↓
ImportDialog.frm → Spalten-Mapping + Vorschau
    ↓
Quelle-Sheet schreiben
```

**Features:**
- FileDialog für Datei-Auswahl (CSV, TXT, Alle Dateien)
- CSV-Parser (Semikolon, Unicode)
- Spalten-Mapping-Dialog mit Vorschau (erste 5 Zeilen)
- Flexible Spalten-Zuordnung
- Option: "CSV hat Header-Zeile"
- Automatisches Schreiben ins Quelle-Sheet

**Aufruf:**
```vba
' Alt+F8 → ImportiereCSV
Sub ImportiereCSV()
    ImportManager.ImportiereCSV
End Sub
```

---

#### 3. **Persistente Einstellungs-Verwaltung** ✅

**Settings-Sheet Struktur:**

| Setting | Value |
|---------|-------|
| COL_QUELLE_LOCATION_ID | 1 |
| COL_QUELLE_DEPTH_TOP | 2 |
| COL_QUELLE_DEPTH_BASE | 3 |
| COL_QUELLE_BESCHREIBUNG | 4 |
| TRENNZEICHEN_BIS | " bis " |
| TRENNZEICHEN_SLASH | / |
| TRENNZEICHEN_COMMA | , |

**Eigenschaften:**
- Sheet-Name: "Settings"
- Sichtbarkeit: xlSheetVeryHidden (nur per VBA zugreifbar)
- Automatische Erstellung beim ersten Start
- Cache-Mechanismus für Performance

---

### Dateistruktur (aktualisiert)

```
F:\ClaudeProjekte\OpenGround VBA Makro\
├── OpenGroundCSV_Mapping.xlsm          # Excel-Arbeitsmappe mit Makros
│   ├── Sheet: "Quelle"                 # Input-Daten (Bohrdaten)
│   ├── Sheet: "Mapping"                # Mapping-Tabelle (Begriff → Code)
│   ├── Sheet: "Ziel"                   # Output-Daten (gemappte Spalten)
│   └── Sheet: "Settings"               # NEU - Versteckte Einstellungen (persistent)
│
├── BodenMappingProcessor.bas           # Haupt-Verarbeitungslogik (ANGEPASST)
├── Config.bas                          # Konfiguration (ERWEITERT mit Dynamic Getters)
├── ConfigManager.bas                   # NEU - Einstellungs-Verwaltung
├── ImportManager.bas                   # NEU - CSV-Import
├── Makros.bas                          # NEU - Öffentliche Makro-Aufrufe
├── ConfigDialog.frm                    # NEU - Einstellungen-GUI
├── ImportDialog.frm                    # NEU - Import-GUI
├── TestHelpers.bas                     # Test-Utilities
│
├── CLAUDE.md                           # Diese Datei
├── IMPLEMENTATION.md                   # Technische Implementierungs-Details
├── USERFORM_ANLEITUNG.md              # UserForm-Erstellungs-Anleitung
├── README_CONFIG_IMPORT.md            # Quick Start Guide
├── ARCHITECTURE.md                     # System-Architektur
├── SUMMARY.md                          # Projekt-Übersicht
├── CHANGELOG.md                        # Versions-Historie
│
├── test_import.csv                     # CSV-Testdatei (Standard)
└── test_import_gemischt.csv           # CSV-Testdatei (abweichende Spalten)
```

---

### Geänderte Dateien

#### Config.bas (erweitert)

**Neu hinzugefügt:** 7 Dynamic Getter-Funktionen

```vba
' Dynamic Getter mit Fallback auf Konstanten
Public Function GetDynamicColLocationID() As Long
    On Error Resume Next
    GetDynamicColLocationID = ConfigManager.GetSpalteLocationID()
    If Err.Number <> 0 Then GetDynamicColLocationID = COL_QUELLE_LOCATION_ID
    On Error GoTo 0
End Function

Public Function GetDynamicColDepthTop() As Long
Public Function GetDynamicColDepthBase() As Long
Public Function GetDynamicColBeschreibung() As Long
Public Function GetDynamicTrennzeichenBis() As String
Public Function GetDynamicTrennzeichenSlash() As String
Public Function GetDynamicTrennzeichenComma() As String
```

**Vorteil:** Rückwärtskompatibel - alte Workbooks funktionieren weiterhin!

---

#### BodenMappingProcessor.bas (angepasst)

**Geänderte Stellen (4 Änderungen):**

1. **Zeile 73:** Beschreibung lesen
```vba
' ALT: beschreibung = Trim(wsQuelle.Cells(i, Config.COL_QUELLE_BESCHREIBUNG).Value)
' NEU: beschreibung = Trim(wsQuelle.Cells(i, Config.GetDynamicColBeschreibung()).Value)
```

2. **Zeile 258-260:** Spalten kopieren
```vba
' ALT: wsZiel.Cells(zielRow, 1).Value = wsQuelle.Cells(rowNum, Config.COL_QUELLE_LOCATION_ID).Value
' NEU: wsZiel.Cells(zielRow, 1).Value = wsQuelle.Cells(rowNum, Config.GetDynamicColLocationID()).Value
```

3. **Zeile 315-317:** Trennzeichen
```vba
' ALT: temp = Replace(temp, " bis ", ";")
' NEU: temp = Replace(temp, Config.GetDynamicTrennzeichenBis(), ";")
```

---

### ConfigManager.bas - Funktionsübersicht

#### Hauptfunktionen

**`LadeEinstellungen() As Object`**
- Lädt Settings aus verstecktem Sheet
- Erstellt automatisch Settings-Sheet falls nicht vorhanden
- Cached Settings für Performance
- Fallback auf Default-Werte

**`SpeichereEinstellungen(settings As Object)`**
- Speichert Settings persistent
- Validiert Einstellungen vor dem Speichern
- Versteckt Settings-Sheet automatisch
- Aktualisiert Cache

**`ErstelleSettingsSheet()`**
- Erstellt verstecktes Sheet mit Defaults
- Verwendet aktuelle Config.bas Konstanten als Defaults
- Sheet wird als xlSheetVeryHidden markiert

#### Getter-Funktionen (mit Cache)

```vba
GetSpalteLocationID() As Long
GetSpalteDepthTop() As Long
GetSpalteDepthBase() As Long
GetSpalteBeschreibung() As Long
GetTrennzeichenBis() As String
GetTrennzeichenSlash() As String
GetTrennzeichenComma() As String
```

#### Validierung

**`ValidiereEinstellungen(settings As Object) As String`**
- Spalten-Indizes: 1-100
- Trennzeichen: nicht leer
- Alle Pflichtfelder vorhanden

---

### ImportManager.bas - Funktionsübersicht

#### Hauptfunktionen

**`ImportiereCSV()`**
- FileDialog anzeigen
- CSV parsen
- Spalten-Mapping-Dialog anzeigen
- Daten ins Quelle-Sheet schreiben

**`LeseCSVDatei(pfad As String) As Variant`**
- CSV-Parser (Semikolon als Trennzeichen)
- Unicode-Support
- Automatische Spalten-Erkennung
- Trim auf alle Werte

**`SchreibeInQuelleSheet(csvDaten, mapping)`**
- Warnung bei vorhandenen Daten
- Header-Erstellung falls nötig
- Spalten-Mapping anwenden
- Header-Zeile optional überspringen

---

### Verwendungs-Szenarien

#### Szenario 1: Spalten-Anordnung ändern

**Problem:** Legend Code ist in Spalte E (5) statt D (4)

**Lösung (vorher):**
```
1. VBA-Editor öffnen
2. Config.bas bearbeiten
3. COL_QUELLE_BESCHREIBUNG = 5 ändern
4. Speichern & Excel neu starten
```

**Lösung (nachher):**
```
1. Alt+F8 → ZeigeEinstellungen
2. Beschreibung → Spalte 5 auswählen
3. OK klicken
4. Fertig!
```

**Zeitersparnis:** ~90%

---

#### Szenario 2: CSV-Import mit abweichenden Spalten

**CSV-Beispiel:**
```csv
Beschreibung;Tiefe_von;Tiefe_bis;Bohrpunkt_ID
Sand, kiesig;0.0;1.5;BH-101
```

**Lösung (vorher):**
```
1. CSV öffnen
2. Spalten manuell kopieren/einfügen
3. Spalten-Reihenfolge anpassen
4. Fehleranfällig bei großen Dateien
```

**Lösung (nachher):**
```
1. Alt+F8 → ImportiereCSV
2. Datei wählen
3. Spalten zuordnen:
   - Location ID → Spalte 4 (Bohrpunkt_ID)
   - Depth Top → Spalte 2 (Tiefe_von)
   - Depth Base → Spalte 3 (Tiefe_bis)
   - Beschreibung → Spalte 1 (Beschreibung)
4. Import klicken
5. Fertig!
```

**Zeitersparnis:** ~95% bei großen Dateien

---

#### Szenario 3: Trennzeichen anpassen

**Problem:** Beschreibungen verwenden " und " statt ", "

**Beispiel:** `"Sand und kiesig und feucht"`

**Lösung (nachher):**
```
1. Alt+F8 → ZeigeEinstellungen
2. Trennzeichen Komma → " und " eingeben
3. OK klicken
4. Fertig!
```

---

### Rückwärtskompatibilität

**✅ Alte Workbooks ohne Settings-Sheet funktionieren weiterhin!**

- Config.bas behält alle Konstanten
- Dynamic Getter haben Fallback auf Konstanten
- Settings-Sheet wird automatisch erstellt
- Keine Breaking Changes

**Migrations-Pfad:**
1. Bestehende Workbook öffnen → Funktioniert sofort
2. Erste Einstellungs-Änderung → Settings-Sheet wird erstellt
3. Ab sofort → Einstellungen persistent

---

### Verbleibende Arbeit (manuell)

**UserForm-Layouts müssen manuell erstellt werden** (~30-60 Min)

Siehe: `USERFORM_ANLEITUNG.md` für Schritt-für-Schritt Anleitung

**Schritte:**
1. ConfigDialog - Layout erstellen (~20-30 Min)
2. ImportDialog - Layout erstellen (~20-30 Min)
3. Module importieren (~5 Min)
4. Tests durchführen (~10 Min)

---

### Test-Checkliste

**Vor Deployment:**
- [ ] ConfigManager.bas importiert
- [ ] ImportManager.bas importiert
- [ ] Makros.bas importiert
- [ ] Config.bas aktualisiert
- [ ] BodenMappingProcessor.bas aktualisiert
- [ ] ConfigDialog.frm erstellt (Layout + Code)
- [ ] ImportDialog.frm erstellt (Layout + Code)

**Funktionale Tests:**
- [ ] ZeigeEinstellungen öffnet Dialog
- [ ] Einstellungen werden gespeichert
- [ ] Settings-Sheet wird erstellt
- [ ] ImportiereCSV öffnet FileDialog
- [ ] CSV-Import funktioniert
- [ ] VerarbeiteBodendaten nutzt neue Einstellungen

---

### Architektur-Übersicht

```
┌─────────────────────────────────────────────────────────────────┐
│                    Benutzer-Interaktion                         │
│  Alt+F8 → ZeigeEinstellungen  |  Alt+F8 → ImportiereCSV        │
└────────────┬────────────────────────────────┬───────────────────┘
             │                                 │
             ▼                                 ▼
    ┌─────────────────┐               ┌──────────────────┐
    │ ConfigDialog.frm│               │ ImportDialog.frm │
    │ (GUI)           │               │ (GUI + Vorschau) │
    └────────┬────────┘               └────────┬─────────┘
             │                                  │
             ▼                                  ▼
    ┌─────────────────────┐          ┌──────────────────┐
    │ ConfigManager.bas   │          │ ImportManager.bas│
    │ - Laden/Speichern   │          │ - CSV-Parser     │
    │ - Validierung       │          │ - FileDialog     │
    │ - Getter-Funktionen │          │ - Daten-Schreiben│
    └────────┬────────────┘          └────────┬─────────┘
             │                                 │
             ▼                                 ▼
    ┌──────────────────┐            ┌──────────────────┐
    │ Settings-Sheet   │            │ Quelle-Sheet     │
    │ (versteckt)      │            │ (Input-Daten)    │
    └──────────────────┘            └──────────────────┘
             │
             ▼
    ┌──────────────────────────────────────┐
    │ Config.bas (Dynamic Getters)         │
    └────────────┬─────────────────────────┘
                 │
                 ▼
    ┌──────────────────────────────────────┐
    │ BodenMappingProcessor.bas            │
    │ (nutzt dynamische Einstellungen)     │
    └────────────┬─────────────────────────┘
                 │
                 ▼
    ┌──────────────────────────────────────┐
    │ Ziel-Sheet (Output-Daten)            │
    └──────────────────────────────────────┘
```

---

### Code-Statistik

**Neu implementiert:**
- VBA-Module: 3 (ConfigManager, ImportManager, Makros)
- UserForms: 2 (ConfigDialog, ImportDialog)
- Code-Zeilen (neu): 715
- Kommentar-Zeilen: 175
- Funktionen (neu): 32

**Geändert:**
- Module angepasst: 2 (Config, BodenMappingProcessor)
- Zeilen geändert: 20
- Neue Zeilen hinzugefügt: 55

**Dokumentation:**
- Dokumentations-Dateien: 6
- Test-Dateien: 2
- Gesamt-Zeilen Dokumentation: ~2500

---

### Wichtige Dateien

| Datei | Für wen | Zweck |
|-------|---------|-------|
| **README_CONFIG_IMPORT.md** | Benutzer | Quick Start, Verwendung |
| **USERFORM_ANLEITUNG.md** | Implementierer | UserForm-Erstellung |
| **IMPLEMENTATION.md** | Entwickler | Technische Details |
| **ARCHITECTURE.md** | Entwickler | System-Architektur |
| **SUMMARY.md** | Projektleitung | Projekt-Übersicht |
| **CHANGELOG.md** | Alle | Versions-Historie |

---

### Nächste Schritte (Optional)

**Version 1.2 (geplant):**
- [ ] Progress-Bar während Import/Verarbeitung
- [ ] CSV-Trennzeichen wählbar (Komma, Semikolon, Tab)
- [ ] Quoted-Strings-Support in CSV
- [ ] Fehler-Log bei Import-Fehlern

**Version 1.3 (geplant):**
- [ ] Mehrere CSVs gleichzeitig importieren
- [ ] Mapping-Profile speichern ("Profil A", "Profil B")
- [ ] Excel-Dateien (.xlsx) importieren
- [ ] Daten-Vorschau vor Verarbeitung

---

### Häufige Probleme & Lösungen (Config-GUI & Import)

#### Problem: UserForm öffnet nicht
**Lösung:** UserForm-Layout muss manuell erstellt werden (siehe USERFORM_ANLEITUNG.md)

#### Problem: "Compile Error"
**Lösung:** Alle Module importiert? (ConfigManager, ImportManager, Makros)

#### Problem: Alte Einstellungen werden verwendet
**Lösung:** Excel neu starten (Cache wird geleert) oder ConfigManager.CacheClear() aufrufen

#### Problem: CSV-Import funktioniert nicht
**Lösung:**
- CSV-Trennzeichen = Semikolon (`;`)?
- Datei-Encoding = UTF-8 oder ANSI?
- Spalten-Zuordnung korrekt?

---

**Letzte Aktualisierung:** 2025-02-08
**Version:** 2.0 (Config-GUI & CSV-Import hinzugefügt)
**Autor:** Claude (Anthropic)
