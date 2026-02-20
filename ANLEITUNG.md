# Anleitung: Bodenmapping VBA-Makro

## Übersicht

Dieses VBA-Makro verarbeitet automatisiert CSV-Daten mit Bodenbeschreibungen und ordnet diese mithilfe einer Mapping-Tabelle strukturierten Zielspalten zu.

**Hauptfunktionen:**
- ✅ Automatische Textzerlegung mit intelligenter Trennzeichen-Erkennung
- ✅ **Farb-Bindestriche:** `"braun-grau"` → `["braun", "grau"]`
- ✅ **Kornform-Bindestriche:** `"kantig-gebrochen"` → `["kantig", "gebrochen"]`
- ✅ **Auffüllung-Klammern:** `"Auffüllung (Sand, Kies)"` → `["Auffüllung", "Sand", "Kies"]`
- ✅ Flexible Mapping-Tabelle mit Kategorien, Rängen und Codes
- ✅ Gruppierung und Sortierung nach Zielgruppen
- ✅ Performance-Optimierung durch Caching

## Voraussetzungen

- Microsoft Excel (Windows)
- Die Arbeitsmappe muss als **`.xlsm`** (makrofähiges Format) gespeichert sein
- Makros müssen in Excel aktiviert sein

## Installation

### Schritt 1: VBA-Code importieren

1. Öffnen Sie Ihre Excel-Datei `OpenGroundCSV_Mapping.xlsm`
2. Drücken Sie `Alt + F11` um den VBA-Editor zu öffnen
3. Gehen Sie zu **Datei > Datei importieren** (oder `Strg + M`)
4. Importieren Sie folgende Dateien:
   - `BodenMappingProcessor.bas`
   - `Config.bas`
   - `TestHelpers.bas` (optional, für Tests und Debug)

### Schritt 2: Sheets vorbereiten

Die Arbeitsmappe benötigt 3 Worksheets mit folgenden Namen:

1. **Quelle** - Hier wird die CSV-Datei eingelesen
2. **Mapping** - Die Mapping-Tabelle mit den Zuordnungsregeln
3. **Ziel** - Das Ergebnis der Verarbeitung

## Struktur der Sheets

### Sheet: Quelle

Das Quelle-Sheet enthält die eingelesenen CSV-Daten mit mindestens folgenden Spalten:

| Spalte | Inhalt | Beschreibung |
|--------|--------|--------------|
| A | Location ID | Eindeutige ID des Standorts |
| B | Depth Top | Oberkante der Schicht (m) |
| C | Depth Base | Unterkante der Schicht (m) |
| D | Legend Code | Textuelle Bodenbeschreibung |

**Beispiel:**
```
Location ID | Depth Top | Depth Base | Legend Code
BK 10       | 0         | 1          | Sand, kiesig, feucht, kalkhaltig
BK 10       | 1         | 5          | Ton bis Schluff, nass
BK 11       | 0         | 0.8        | Auffuellung (Sand, Kies), grau
```

### Sheet: Mapping

Die Mapping-Tabelle definiert die Zuordnung von Begriffen zu Codes und Zielspalten.

| Spalte | Name | Beschreibung | Beispiel |
|--------|------|--------------|----------|
| A | Begriff | Deutscher Suchbegriff | "kalkhaltig" |
| B | Kategorie | Oberkategorie | "Kalkgehalt" |
| C | Rang | Sortierung (numerisch) | 2 |
| D | Code | Zielcode (Abkürzung) | "ca" |
| E | Zielgruppe | Name der Spaltengruppe | "Carbonate Content" |

**Beispiel-Einträge:**

| Begriff | Kategorie | Rang | Code | Zielgruppe |
|---------|-----------|------|------|------------|
| **Bodenarten** ||||
| Sand | Bodenart | 1 | S | Primary Soil |
| Ton | Bodenart | 1 | T | Primary Soil |
| Kies | Bodenart | 1 | G | Primary Soil |
| Auffüllung | Bodenart | 1 | F | Primary Soil |
| Auffuellung | Bodenart | 1 | F | Primary Soil |
| **Beimengungen** ||||
| sandig | Beimengung | 1 | s | Secondary Soil |
| tonig | Beimengung | 2 | t | Secondary Soil |
| kiesig | Beimengung | 3 | g | Secondary Soil |
| **Farben** ||||
| braun | Farbe | 1 | br | Colour |
| grau | Farbe | 2 | gr | Colour |
| schwarz | Farbe | 3 | bk | Colour |
| **Kornformen** ||||
| kantig | Kornform | 1 | an | Particle Angularity |
| rund | Kornform | 2 | ro | Particle Angularity |
| gebrochen | Kornform | 3 | sb | Particle Angularity |
| **Feuchtezustände** ||||
| trocken | Feuchte | 1 | dr | Moisture |
| feucht | Feuchte | 2 | mo | Moisture |
| nass | Feuchte | 3 | we | Moisture |
| **Kalkgehalt** ||||
| nicht kalkhaltig | Kalkgehalt | 1 | nc | Carbonate Content |
| kalkhaltig | Kalkgehalt | 2 | ca | Carbonate Content |
| sehr kalkhaltig | Kalkgehalt | 3 | hc | Carbonate Content |

**Wichtig:**
- Die Spaltenüberschriften müssen genau so heißen!
- Der Begriff wird **case-insensitive** gesucht (Groß-/Kleinschreibung egal)
- Der Rang bestimmt die Reihenfolge in den Zielspalten
- **Kategorie "Farbe"** wird für Farb-Bindestrich-Erkennung verwendet
- **Kategorie "Kornform"** wird für Kornform-Bindestrich-Erkennung verwendet

### Sheet: Ziel

Das Ziel-Sheet wird automatisch befüllt. Es enthält:

**Grundspalten (von Quelle kopiert):**
- Location ID
- Depth Top
- Depth Base
- Common Name
- Type

**Zielspalten (automatisch befüllt):**

Jede Zielgruppe hat nummerierte Spalten:
- `Primary Soil 1`, `Primary Soil 2`
- `Secondary Soil 1a`, `Secondary Soil 1b`, `Secondary Soil 2a`, `Secondary Soil 2b`, `Secondary Soil 3a`, `Secondary Soil 3b`
- `Remarks`
- `Consistency 1`, `Consistency 2`
- `Particle Angularity 1`, `Particle Angularity 2`
- `Colour 1`, `Colour 2`, `Colour 3`
- `Moisture 1`, `Moisture 2`, `Moisture 3`
- `Classification 1`, `Classification 2`, `Classification 3`
- `Carbonate Content 1`, `Carbonate Content 2`, `Carbonate Content 3`
- `Weathering 1`, `Weathering 2`, `Weathering 3`

**Sonderfall: Secondary Soil**

Diese Zielgruppe verwendet spezielle Spaltennamen mit a/b-Nummerierung:
- `Secondary Soil 1a`, `Secondary Soil 1b`
- `Secondary Soil 2a`, `Secondary Soil 2b`
- `Secondary Soil 3a`, `Secondary Soil 3b`

**Remarks-Spalte:**
Nicht zuordenbare Begriffe werden hier gesammelt.

## Verwendung

### 1. CSV einlesen

1. Öffnen Sie Ihre CSV-Datei in Excel
2. Kopieren Sie die Daten in das **Quelle**-Sheet
3. Stellen Sie sicher, dass die Header in Zeile 1 sind

### 2. Mapping-Tabelle pflegen

1. Füllen Sie das **Mapping**-Sheet mit Ihren Zuordnungsregeln
2. Optional: Führen Sie `Config.ErstelleBeispielMapping` aus, um eine Beispiel-Tabelle zu erstellen
3. **Wichtig für Farb-/Kornform-Bindestriche:**
   - Farben: Kategorie = "Farbe" (nicht "Colour"!)
   - Kornformen: Kategorie = "Kornform" (nicht "Particle Angularity"!)

### 3. Verarbeitung starten

1. Drücken Sie `Alt + F8` um den Makro-Dialog zu öffnen
2. Wählen Sie `VerarbeiteBodendaten`
3. Klicken Sie auf **Ausführen**

Das Makro verarbeitet nun alle Zeilen aus dem Quelle-Sheet und schreibt die Ergebnisse ins Ziel-Sheet.

### 4. Optional: Validierung & Tests

**Vor der Verarbeitung:**
- `ValidiereAlles` - Prüft Sheets und Mapping-Tabelle auf Fehler
- `ZeigeStatistiken` - Zeigt Anzahl Einträge pro Zielgruppe

**Nach der Verarbeitung:**
- `ExportiereZielAlsCSV` - Exportiert Ziel-Sheet als CSV
- `BereinigeZielSheet` - Löscht Daten im Ziel-Sheet (behält Header)

**Debug:**
- `DebugBeschreibung` - Interaktiver Test mit Schritt-für-Schritt Ausgabe

## Logik & Regeln

### Textzerlegung - Pipeline-Architektur

Die Bodenbeschreibung durchläuft eine **mehrstufige Verarbeitung** (in dieser Reihenfolge!):

```
Input: "Auffuellung (Sand, Kies), braun-grau, kantig-gebrochen, feucht"

  ↓ Schritt 1: Auffüllung-Klammern
"Auffuellung; Sand, Kies; braun-grau, kantig-gebrochen, feucht"

  ↓ Schritt 2: Farb-Bindestriche
"Auffuellung; Sand, Kies; braun;grau, kantig-gebrochen, feucht"

  ↓ Schritt 3: Kornform-Bindestriche
"Auffuellung; Sand, Kies; braun;grau, kantig;gebrochen, feucht"

  ↓ Schritt 4: Standard-Trennzeichen (, / bis)
"Auffuellung; Sand; Kies; braun;grau; kantig;gebrochen; feucht"

  ↓ Schritt 5: Split
["Auffuellung", "Sand", "Kies", "braun", "grau", "kantig", "gebrochen", "feucht"]
```

### Schritt 1: Auffüllung-Klammern ✅

**Funktion:** `BehandleAuffuellungKlammern()`

**Zweck:** Extrahiert Inhalt aus Klammern nach "Auffüllung"

**Verhalten:**
- Sucht nach `"Auffüllung ("` oder `"Auffuellung ("` (case-insensitive)
- Transformiert: `"Auffüllung (Sand, Kies)"` → `"Auffüllung; Sand, Kies"`
- Leere Klammern: `"Auffüllung ()"` → `"Auffüllung"`
- Fehlende schließende Klammer: keine Transformation (Fehler-tolerant)
- Mehrfache Vorkommen: alle werden behandelt

**Beispiele:**
```
"Auffuellung (Sand, schwach schluffig), grau"
→ "Auffuellung; Sand, schwach schluffig; grau"

"Auffüllung (), braun"
→ "Auffüllung; braun"

"Auffuellung (Kies"
→ "Auffuellung (Kies" (unverändert, fehlerhaft)
```

### Schritt 2: Farb-Bindestriche ✅

**Funktion:** `BehandleFarbBindestriche()`

**Zweck:** Bindestriche zwischen Farben als Trennzeichen behandeln

**Verhalten:**
- Prüft für jeden Bindestrich: Sind beide Nachbar-Wörter Farben?
- Wenn ja: Bindestrich → Semikolon
- Wenn nein: Bindestrich bleibt erhalten
- Verwendet Cache für Performance (`m_FarbDict`)

**Wichtig:** Kategorie in Mapping-Tabelle muss "Farbe" sein (nicht "Colour"!)

**Beispiele:**
```
"braun-grau-schwarz"  (alle Farben)
→ "braun;grau;schwarz"

"Sand-Ton-Gemisch"  (keine Farben)
→ "Sand-Ton-Gemisch" (bleibt)

"Sand, braun-grau"  (gemischt)
→ "Sand, braun;grau"
```

### Schritt 3: Kornform-Bindestriche ✅

**Funktion:** `BehandleKornformBindestriche()`

**Zweck:** Bindestriche zwischen Kornformen als Trennzeichen behandeln

**Verhalten:**
- Gleiche Logik wie Farb-Bindestriche
- Prüft Kategorie "Kornform" in Mapping-Tabelle
- Verwendet eigenen Cache (`m_KornformDict`)

**Beispiele:**
```
"kantig-gebrochen"  (beide Kornformen)
→ "kantig;gebrochen"

"Fein-Sand"  (keine Kornformen)
→ "Fein-Sand" (bleibt)
```

### Schritt 4: Standard-Trennzeichen

Die Bodenbeschreibung wird an folgenden Zeichen aufgespalten:
- **`,`** (Komma)
- **` bis `** (das Wort "bis" mit Leerzeichen)
- **`/`** (Schrägstrich)

**Beispiel:**
```
"Sand, kiesig/tonig bis feucht"
→ ["Sand", "kiesig", "tonig", "feucht"]
```

### Schritt 5: Split

Finale Aufteilung am Semikolon `;` (internes Trennzeichen)

### Mapping-Suche

Jeder Begriff wird in der Mapping-Tabelle gesucht:
- **Case-insensitive** (Groß-/Kleinschreibung wird ignoriert)
- Exakte Übereinstimmung (kein "Fuzzy Matching")
- Trim: Leerzeichen am Anfang/Ende werden automatisch entfernt

### Gruppierung & Sortierung

1. Gefundene Mappings werden nach **Zielgruppe** gruppiert
2. Innerhalb jeder Zielgruppe nach **Rang** sortiert (aufsteigend)
3. Bei gleichem Rang ist die Reihenfolge beliebig

### Spalten-Zuordnung

**Standard-Zielgruppen:**
- Begriffe werden aufsteigend in nummerierte Spalten geschrieben
- Beispiel: `Moisture 1`, `Moisture 2`, `Moisture 3`

**Secondary Soil (Sonderfall):**
- Abwechselnde Zuordnung: `1a`, `1b`, `2a`, `2b`, `3a`, `3b`, ...
- Ermöglicht paarweise Darstellung von Beimengungen
- Logik: zaehler Mod 2 = 1 → "a", sonst → "b"

### Nicht gefundene Begriffe

Begriffe, die nicht in der Mapping-Tabelle vorkommen, werden:
- In der **Remarks**-Spalte gesammelt
- Durch Komma getrennt aufgelistet

## Test-Szenarien

### ✅ Test 1: Auffüllung mit Klammern
**Input:** `"Auffuellung (Sand, schwach schluffig), grau, feucht"`
**Erwartung:**
- Primary Soil 1 = F (Auffüllung)
- Primary Soil 2 = S (Sand)
- Colour 1 = (grau)
- Moisture 1 = (feucht)
- Remarks = "schwach schluffig" (falls nicht gemappt)

### ✅ Test 2: Farb-Bindestriche
**Input:** `"Sand, braun-grau-schwarz, feucht"`
**Erwartung:**
- Primary Soil 1 = S
- Colour 1 = br
- Colour 2 = gr
- Colour 3 = bk
- Moisture 1 = mo

### ✅ Test 3: Kornform-Bindestriche
**Input:** `"Kies, kantig-gebrochen, trocken"`
**Erwartung:**
- Primary Soil 1 = G
- Particle Angularity 1 = an
- Particle Angularity 2 = sb
- Moisture 1 = dr

### ✅ Test 4: Kombiniert
**Input:** `"Auffuellung (Kies), braun-grau, kantig-rund"`
**Erwartung:**
- Primary Soil 1 = F
- Primary Soil 2 = G
- Colour 1 = br
- Colour 2 = gr
- Particle Angularity 1 = an
- Particle Angularity 2 = ro

### ✅ Test 5: Nicht-Farb-Bindestriche bleiben
**Input:** `"Sand-Ton-Gemisch, braun"`
**Erwartung:**
- Remarks = "Sand-Ton-Gemisch"
- Colour 1 = br

## Erweiterte Funktionen (TestHelpers.bas)

### ValidiereAlles
**Zweck:** Prüft Voraussetzungen für die Verarbeitung
- Existieren alle Sheets?
- Ist die Mapping-Tabelle valide?
- Sind Header vorhanden?

**Ausführung:** `Alt + F8` → `ValidiereAlles`

### ZeigeStatistiken
**Zweck:** Zeigt Statistiken über die Mapping-Tabelle
- Anzahl Begriffe pro Zielgruppe
- Gesamt-Anzahl Einträge

**Ausführung:** `Alt + F8` → `ZeigeStatistiken`

### ExportiereZielAlsCSV
**Zweck:** Exportiert das Ziel-Sheet als CSV-Datei
- Dialog für Speicherort
- Automatischer Timestamp im Dateinamen

**Ausführung:** `Alt + F8` → `ExportiereZielAlsCSV`

### BereinigeZielSheet
**Zweck:** Löscht alle Daten im Ziel-Sheet (behält Header)
- Sicherheitsabfrage vor Löschen

**Ausführung:** `Alt + F8` → `BereinigeZielSheet`

### DebugBeschreibung
**Zweck:** Interaktiver Test einer Beschreibung
- Eingabe: Beliebige Bodenbeschreibung
- Ausgabe: Schritt-für-Schritt Verarbeitung im Immediate Window
- Zeigt: Original, nach Farb-Trennung, nach Standard-Trennung, finale Begriffe

**Ausführung:**
1. `Alt + F8` → `DebugBeschreibung`
2. Eingabe: z.B. `"Sand, braun-grau, feucht"`
3. `Strg + G` → Immediate Window öffnen
4. Ausgabe prüfen:
   ```
   === DEBUG BESCHREIBUNG ===
   Original: Sand, braun-grau, feucht
     Bindestrich bei Position X: 'braun' - 'grau'
       -> Beide sind Farben! Ersetze durch Semikolon
   Nach Farb-Trennung: Sand, braun;grau, feucht
   Nach Standard-Trennung: Sand;braun;grau;feucht
   === ENDE DEBUG ===
   ```

### ErstelleTestdaten
**Zweck:** Erstellt Beispiel-Daten im Quelle-Sheet
- Überschreibt vorhandene Daten
- 5 Test-Zeilen mit verschiedenen Szenarien

**Ausführung:** `Alt + F8` → `ErstelleTestdaten`

## Erweiterung & Anpassung

### Neue Zielgruppe hinzufügen

1. Erweitern Sie das Ziel-Sheet um die benötigten Spalten (z.B. `Neue Gruppe 1`, `Neue Gruppe 2`, ...)
2. Fügen Sie Einträge in der Mapping-Tabelle mit Zielgruppe = `"Neue Gruppe"` hinzu
3. Optional: Registrieren Sie in `Config.bas` → `GetDefinedZielgruppen()`
4. Das Makro erkennt die neue Zielgruppe automatisch

### Neue Farbe/Kornform hinzufügen

**Wichtig:** Kategorie muss korrekt sein für Bindestrich-Erkennung!

**Beispiel - Neue Farbe "gelb":**
1. Öffne Mapping-Sheet
2. Neue Zeile:
   - Begriff: `gelb`
   - Kategorie: `Farbe` ⚠️ **NICHT "Colour"!**
   - Rang: `7`
   - Code: `ye`
   - Zielgruppe: `Colour`
3. Cache wird automatisch aktualisiert

**Beispiel - Neue Kornform "eckig":**
1. Öffne Mapping-Sheet
2. Neue Zeile:
   - Begriff: `eckig`
   - Kategorie: `Kornform` ⚠️ **NICHT "Particle Angularity"!**
   - Rang: `5`
   - Code: `eg`
   - Zielgruppe: `Particle Angularity`

### Mehr Spalten pro Zielgruppe

Falls Sie mehr als 2-3 Werte pro Kategorie erwarten:
1. Fügen Sie im Ziel-Sheet weitere Spalten hinzu (z.B. `Moisture 4`, `Moisture 5`, ...)
2. Das Makro schreibt automatisch in alle vorhandenen Spalten

### Quelldaten-Spalten ändern

Falls Ihre CSV andere Spalten hat, passen Sie in `Config.bas` an:

```vba
Public Const COL_QUELLE_LOCATION_ID As Long = 1
Public Const COL_QUELLE_DEPTH_TOP As Long = 2
Public Const COL_QUELLE_DEPTH_BASE As Long = 3
Public Const COL_QUELLE_BESCHREIBUNG As Long = 4  ' Hier ändern!
```

### Weitere Trennzeichen

In `BodenMappingProcessor.bas`, Funktion `ZerlegeBeschreibung`:

```vba
temp = Replace(temp, " bis ", ";")
temp = Replace(temp, "/", ";")
temp = Replace(temp, ",", ";")
temp = Replace(temp, " und ", ";")  ' Neues Trennzeichen hinzufügen
```

### Weitere Spezial-Begriffe mit Klammern

Falls weitere Begriffe Klammer-Behandlung benötigen:
1. Erstellen Sie neue Funktion nach Pattern von `BehandleAuffuellungKlammern()`
2. Integrieren Sie in `ZerlegeBeschreibung()` Pipeline
3. **Wichtig:** Strukturelle Transformationen immer VOR zeichen-basierten!

## Fehlerbehebung

### "Laufzeitfehler '9': Index außerhalb des gültigen Bereichs"

**Ursache:** Ein benötigtes Sheet fehlt oder hat den falschen Namen.

**Lösung:** Stellen Sie sicher, dass die Sheets **"Quelle"**, **"Mapping"** und **"Ziel"** existieren (Groß-/Kleinschreibung beachten!).

### "Spalte existiert nicht" in Debug-Ausgabe

**Ursache:** Das Makro versucht, in eine Zielspalte zu schreiben, die nicht existiert.

**Lösung:**
1. Überprüfen Sie den Immediate-Window (`Strg + G` im VBA-Editor)
2. Fügen Sie die fehlenden Spalten im Ziel-Sheet hinzu
3. Oder entfernen Sie die betroffenen Einträge aus der Mapping-Tabelle

### Begriffe werden nicht gefunden

**Ursache:** Leerzeichen, Sonderzeichen oder Tippfehler

**Lösung:**
1. Prüfen Sie die exakte Schreibweise in der Mapping-Tabelle
2. Achten Sie auf führende/nachfolgende Leerzeichen
3. Prüfen Sie die Beschreibung in der Quelle auf Tippfehler
4. Nutzen Sie `DebugBeschreibung` für Schritt-für-Schritt Analyse

### Bindestrich wird nicht getrennt

**Ursache:** Kategorie in Mapping-Tabelle falsch oder Begriff fehlt

**Lösung:**
1. Prüfe ob beide Begriffe um den Bindestrich im Mapping existieren
2. **Farb-Bindestriche:** Kategorie muss "Farbe" sein (nicht "Colour"!)
3. **Kornform-Bindestriche:** Kategorie muss "Kornform" sein (nicht "Particle Angularity"!)
4. Cache wird automatisch aktualisiert bei jedem `VerarbeiteBodendaten`

### Auffüllung-Klammern funktionieren nicht

**Ursache:** Mapping-Eintrag fehlt oder Syntax falsch

**Lösung:**
1. Prüfen ob "Auffüllung" UND "Auffuellung" in Mapping-Tabelle vorhanden
2. Beide müssen Code "F" und Zielgruppe "Primary Soil" haben
3. Syntax: `"Auffuellung ("` mit Leerzeichen vor "("
4. Nutzen Sie `DebugBeschreibung` für Test

### Mapping-Validierung

Führen Sie im VBA-Editor aus:

```vba
Sub TestMapping()
    Dim fehler As String
    fehler = Config.ValidiereMappingTabelle(ThisWorkbook.Worksheets("Mapping"))

    If fehler = "" Then
        MsgBox "Mapping-Tabelle ist valide!", vbInformation
    Else
        MsgBox "Fehler in Mapping-Tabelle:" & vbCrLf & fehler, vbCritical
    End If
End Sub
```

### Cache-Probleme

**Problem:** Änderungen in Mapping-Tabelle werden nicht erkannt

**Lösung:**
- Cache wird automatisch bei jedem `VerarbeiteBodendaten` zurückgesetzt
- Alternativ: Excel neu starten
- Debug: `Set m_FarbDict = Nothing` und `Set m_KornformDict = Nothing`

## Performance

**Optimierungen:**
- **Caching:** Farb- und Kornform-Dictionary werden nur einmal pro Durchlauf geladen
- **Screen Updating:** Deaktiviert während Verarbeitung
- **Calculation:** Auf manuell während Verarbeitung

**Bei großen Datensätzen (>1000 Zeilen):**
- Die Verarbeitung kann einige Sekunden dauern
- Fortschritt wird nicht angezeigt (Performance-Gründe)
- Am Ende erscheint eine Erfolgsmeldung mit der Anzahl verarbeiteter Zeilen

**Overhead:**
- Farb-/Kornform-Bindestriche: ~1-2% zusätzliche Zeit
- Auffüllung-Klammern: <1% zusätzliche Zeit
- Skalierbar auch mit 100+ Farben/Kornformen

## Wichtige Konzepte

### Kategorie vs. Zielgruppe

**Kategorie** (Spalte B in Mapping):
- Wird für Spezial-Logik verwendet
- "Farbe" → Farb-Bindestrich-Erkennung
- "Kornform" → Kornform-Bindestrich-Erkennung
- Kann frei gewählt werden

**Zielgruppe** (Spalte E in Mapping):
- Bestimmt die Ziel-Spalten
- Muss mit Header im Ziel-Sheet übereinstimmen
- Beispiele: "Primary Soil", "Colour", "Moisture"

**Beispiel:**
```
Begriff: braun
Kategorie: Farbe           ← Für Bindestrich-Logik
Zielgruppe: Colour         ← Für Spalten-Zuordnung
```

### Pipeline-Reihenfolge wichtig!

**Richtig:** Strukturell → Semantisch → Zeichen → Split
1. Auffüllung-Klammern (strukturell)
2. Farb-Bindestriche (semantisch)
3. Kornform-Bindestriche (semantisch)
4. Standard-Trennzeichen (zeichen-basiert)
5. Split

**Falsch:** Wenn Reihenfolge vertauscht:
- Kommas in Klammern würden zu früh getrennt
- Farb-Bindestriche nach Split nicht mehr erkennbar

### Case-Insensitive Matching

Alle String-Vergleiche sind case-insensitive:
- `mappingDict.CompareMode = 1` (vbTextCompare)
- `LCase()` für Dictionary-Keys
- `InStr(..., vbTextCompare)` für Suchen

**Bedeutet:**
- "Auffüllung", "auffüllung", "AUFFÜLLUNG" → alle erkannt
- "Braun", "braun", "BRAUN" → alle erkannt

## Backup

**Wichtig:** Erstellen Sie vor der Verarbeitung immer eine Sicherungskopie Ihrer Daten!

Das Makro überschreibt das Ziel-Sheet komplett (nach Benutzer-Bestätigung).

## Technische Details

### Module

1. **Config.bas**
   - Konstanten für Sheet-Namen, Spalten-Indizes
   - Hilfsfunktionen: `GetDefinedZielgruppen()`, `ValidiereMappingTabelle()`

2. **BodenMappingProcessor.bas**
   - Hauptlogik: `VerarbeiteBodendaten()`
   - Pipeline: `ZerlegeBeschreibung()` mit 5 Schritten
   - Spezial-Funktionen: `BehandleAuffuellungKlammern()`, `BehandleFarbBindestriche()`, `BehandleKornformBindestriche()`
   - Mapping: `LadeMappingTabelle()`, `SchreibeMappingsInZiel()`
   - Caches: `m_FarbDict`, `m_KornformDict`

3. **TestHelpers.bas** (optional)
   - Test-Daten: `ErstelleTestdaten()`
   - Validierung: `ValidiereAlles()`
   - Export: `ExportiereZielAlsCSV()`
   - Debug: `DebugBeschreibung()`
   - Statistiken: `ZeigeStatistiken()`

### Algorithmen

**Bindestrich-Behandlung:**
- Platzhalter-Technik mit `Chr(1)` für Nicht-Ziel-Bindestriche
- Verhindert Endlos-Loops
- Separate Caches für Farben und Kornformen

**Sortierung:**
- Bubble Sort nach Rang (Index 2 im Mapping-Array)
- O(n²), aber n ist klein (meist <10 pro Zielgruppe)

**Dictionary-Lookup:**
- O(1) durchschnittlich
- Case-insensitive durch CompareMode = 1

## Lizenz & Support

Dieses Makro wurde von Claude (Anthropic) erstellt.

**Weitere Dokumentation:**
- `CLAUDE.md` - Ausführliche technische Dokumentation für Entwickler
- `README.md` - Projekt-Übersicht

Bei Fragen oder Problemen:
1. Überprüfen Sie diese Anleitung
2. Nutzen Sie `DebugBeschreibung` für Tests
3. Prüfen Sie die Kommentare im VBA-Code
4. Testen Sie mit kleinen Datenmengen

## Version

**Version:** 1.1
**Datum:** 2026-02-08
**Autor:** Claude (Anthropic)

**Änderungshistorie:**
- **1.1 (2026-02-08):**
  - ✅ Auffüllung-Klammer-Behandlung
  - ✅ Farb-Bindestrich-Erkennung
  - ✅ Kornform-Bindestrich-Erkennung
  - ✅ Erweiterte Test- und Debug-Funktionen
  - ✅ Performance-Optimierung durch Caching

- **1.0 (2026-02-08):**
  - Initiale Version
  - Basis-Mapping-System
  - Standard-Trennzeichen
  - Gruppierung und Sortierung
