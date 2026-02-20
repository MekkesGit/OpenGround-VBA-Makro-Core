# Architektur-Dokumentation

## System-Übersicht

```
┌─────────────────────────────────────────────────────────────────┐
│                    Excel Workbook                               │
│  OpenGroundCSV_Mapping.xlsm                                     │
├─────────────────────────────────────────────────────────────────┤
│                                                                 │
│  ┌──────────────┐  ┌──────────────┐  ┌──────────────┐         │
│  │   Quelle     │  │   Mapping    │  │   Ziel       │         │
│  │   (Input)    │  │   (Regeln)   │  │   (Output)   │         │
│  └──────────────┘  └──────────────┘  └──────────────┘         │
│                                                                 │
│  ┌──────────────┐                                              │
│  │   Settings   │  (versteckt, persistent)                     │
│  └──────────────┘                                              │
│                                                                 │
└─────────────────────────────────────────────────────────────────┘

┌─────────────────────────────────────────────────────────────────┐
│                    VBA-Module                                   │
├─────────────────────────────────────────────────────────────────┤
│                                                                 │
│  ┌─────────────────────────────────────────────────────┐       │
│  │  Makros.bas (Public Interface)                      │       │
│  │  ┌──────────────────┐  ┌──────────────────┐        │       │
│  │  │ ZeigeEinstellungen│  │ ImportiereCSV    │        │       │
│  │  └────────┬──────────┘  └────────┬─────────┘        │       │
│  └───────────┼──────────────────────┼──────────────────┘       │
│              │                       │                          │
│              ▼                       ▼                          │
│  ┌───────────────────┐   ┌──────────────────────┐             │
│  │ ConfigDialog.frm  │   │ ImportDialog.frm     │             │
│  │ (GUI)             │   │ (GUI)                │             │
│  └─────────┬─────────┘   └──────────┬───────────┘             │
│            │                         │                          │
│            ▼                         ▼                          │
│  ┌─────────────────────────────────────────────┐              │
│  │  ConfigManager.bas                          │              │
│  │  ┌──────────────┐  ┌──────────────────┐    │              │
│  │  │ Laden/       │  │ Getter-          │    │              │
│  │  │ Speichern    │  │ Funktionen       │    │              │
│  │  └──────┬───────┘  └────────┬─────────┘    │              │
│  └─────────┼──────────────────┼───────────────┘              │
│            │                   │                               │
│            ▼                   │                               │
│  ┌──────────────────┐          │                               │
│  │ Settings-Sheet   │          │                               │
│  │ (versteckt)      │          │                               │
│  └──────────────────┘          │                               │
│                                 │                               │
│  ┌──────────────────────────────┼───────────────┐             │
│  │  Config.bas                  │               │             │
│  │  ┌────────────┐   ┌──────────▼────────────┐ │             │
│  │  │ Konstanten │   │ Dynamic Getters      │ │             │
│  │  │ (Fallback) │   │ (mit Fallback)       │ │             │
│  │  └────────────┘   └──────────┬───────────┘ │             │
│  └──────────────────────────────┼─────────────┘             │
│                                  │                             │
│                                  ▼                             │
│  ┌────────────────────────────────────────────┐              │
│  │  BodenMappingProcessor.bas                 │              │
│  │  (Hauptverarbeitungs-Logik)                │              │
│  └────────────────────────────────────────────┘              │
│                                                                 │
│  ┌────────────────────────────────────────────┐              │
│  │  ImportManager.bas                         │              │
│  │  ┌──────────────┐  ┌──────────────────┐   │              │
│  │  │ FileDialog   │  │ CSV-Parser       │   │              │
│  │  └──────────────┘  └──────────────────┘   │              │
│  └────────────────────────────────────────────┘              │
│                                                                 │
└─────────────────────────────────────────────────────────────────┘
```

---

## Datenfluss

### 1. Einstellungen ändern

```
Benutzer → Alt+F8 → ZeigeEinstellungen
    ↓
ConfigDialog.frm öffnet
    ↓
ConfigManager.LadeEinstellungen()
    ↓
Settings-Sheet lesen (oder erstellen falls nicht vorhanden)
    ↓
Benutzer ändert Werte
    ↓
ConfigDialog: Validierung
    ↓
ConfigManager.SpeichereEinstellungen()
    ↓
Settings-Sheet schreiben + verstecken
    ↓
Cache aktualisieren
```

### 2. CSV importieren

```
Benutzer → Alt+F8 → ImportiereCSV
    ↓
ImportManager.ImportiereCSV()
    ↓
FileDialog anzeigen
    ↓
Benutzer wählt CSV-Datei
    ↓
ImportManager.LeseCSVDatei()
    ↓
CSV → Array (2D)
    ↓
ImportDialog.frm öffnet
    ↓
Vorschau anzeigen (erste 5 Zeilen)
    ↓
Benutzer ordnet Spalten zu
    ↓
ImportDialog: Validierung
    ↓
Mapping-Dictionary erstellen
    ↓
ImportManager.SchreibeInQuelleSheet()
    ↓
Quelle-Sheet aktualisieren
```

### 3. Daten verarbeiten

```
Benutzer → Alt+F8 → VerarbeiteBodendaten
    ↓
BodenMappingProcessor.VerarbeiteBodendaten()
    ↓
Config.GetDynamicColBeschreibung() [z.B.]
    ↓
ConfigManager.GetSpalteBeschreibung()
    ↓
Settings-Sheet lesen (aus Cache)
    ↓
Spalte 4 (oder konfigurierter Wert)
    ↓
Beschreibung lesen: "Sand, kiesig, feucht"
    ↓
ZerlegeBeschreibung() mit dynamischen Trennzeichen
    ↓
Config.GetDynamicTrennzeichenComma() → ","
    ↓
Begriffe: ["Sand", "kiesig", "feucht"]
    ↓
Mapping → Ziel-Sheet
```

---

## Komponenten-Details

### ConfigManager.bas

**Zweck:** Zentrale Verwaltung persistenter Einstellungen

**Verantwortlichkeiten:**
- Settings aus Sheet laden
- Settings in Sheet speichern
- Settings-Sheet erstellen (falls nicht vorhanden)
- Validierung
- Getter-Funktionen mit Cache

**Abhängigkeiten:**
- Config.bas (für Default-Werte)
- Scripting.Dictionary (für Settings-Speicherung)

**Öffentliche Schnittstelle:**
```vba
LadeEinstellungen() As Object
SpeichereEinstellungen(settings As Object)
ValidiereEinstellungen(settings As Object) As String
GetSpalteLocationID() As Long
GetSpalteDepthTop() As Long
GetSpalteDepthBase() As Long
GetSpalteBeschreibung() As Long
GetTrennzeichenBis() As String
GetTrennzeichenSlash() As String
GetTrennzeichenComma() As String
CacheClear()
```

---

### ImportManager.bas

**Zweck:** CSV-Import mit Spalten-Mapping

**Verantwortlichkeiten:**
- FileDialog anzeigen
- CSV parsen
- Spalten-Mapping-Dialog koordinieren
- Daten ins Quelle-Sheet schreiben

**Abhängigkeiten:**
- Config.bas (für Sheet-Namen)
- ConfigManager.bas (für Spalten-Indizes)
- ImportDialog.frm (für Benutzer-Interaktion)
- Scripting.FileSystemObject (für Datei-Zugriff)

**Öffentliche Schnittstelle:**
```vba
ImportiereCSV()
```

---

### Config.bas

**Zweck:** Zentrale Konfiguration (erweitert)

**Neue Funktionen:**
- Dynamic Getter mit Fallback

**Verantwortlichkeiten:**
- Konstanten bereitstellen (Fallback)
- Dynamic Getter (delegiert an ConfigManager)

**Abhängigkeiten:**
- ConfigManager.bas (optional, mit Fehlerbehandlung)

**Öffentliche Schnittstelle:**
```vba
' Bestehend:
SHEET_QUELLE, SHEET_MAPPING, SHEET_ZIEL (Konstanten)
COL_QUELLE_* (Konstanten)
TRENNZEICHEN_* (Konstanten)

' Neu:
GetDynamicColLocationID() As Long
GetDynamicColDepthTop() As Long
GetDynamicColDepthBase() As Long
GetDynamicColBeschreibung() As Long
GetDynamicTrennzeichenBis() As String
GetDynamicTrennzeichenSlash() As String
GetDynamicTrennzeichenComma() As String
```

---

### BodenMappingProcessor.bas

**Zweck:** Hauptverarbeitungs-Logik (angepasst)

**Änderungen:**
- Verwendet Config.GetDynamic*() statt Config.COL_*
- Nutzt dynamische Trennzeichen

**Verantwortlichkeiten:**
- Bodenbeschreibungen verarbeiten
- Mapping anwenden
- Ziel-Sheet füllen

**Abhängigkeiten:**
- Config.bas (Dynamic Getters)
- Quelle-, Mapping-, Ziel-Sheets

---

### ConfigDialog.frm

**Zweck:** GUI für Einstellungs-Konfiguration

**Verantwortlichkeiten:**
- Einstellungen anzeigen
- Benutzer-Eingaben sammeln
- Validierung
- Speichern delegieren an ConfigManager

**Abhängigkeiten:**
- ConfigManager.bas

**Controls:**
- 4 ComboBoxes (Spalten)
- 3 TextBoxes (Trennzeichen)
- 3 Buttons (OK, Abbrechen, Standard)

---

### ImportDialog.frm

**Zweck:** GUI für CSV-Spalten-Mapping

**Verantwortlichkeiten:**
- CSV-Vorschau anzeigen
- Spalten-Zuordnung sammeln
- Validierung
- Mapping-Dictionary zurückgeben

**Abhängigkeiten:**
- Keine (eigenständig)

**Controls:**
- 1 ListBox (Vorschau)
- 4 ComboBoxes (Spalten-Mapping)
- 1 CheckBox (Header-Option)
- 2 Buttons (Import, Abbrechen)

---

### Makros.bas

**Zweck:** Öffentliche Makro-Schnittstelle

**Verantwortlichkeiten:**
- Entry Points für Alt+F8 Makro-Menü
- Fehlerbehandlung

**Abhängigkeiten:**
- ConfigDialog.frm
- ImportManager.bas

**Öffentliche Schnittstelle:**
```vba
ZeigeEinstellungen()
ImportiereCSV()
```

---

## Datenstrukturen

### Settings-Dictionary

```vba
Scripting.Dictionary:
  "COL_QUELLE_LOCATION_ID" → Long (1-100)
  "COL_QUELLE_DEPTH_TOP" → Long (1-100)
  "COL_QUELLE_DEPTH_BASE" → Long (1-100)
  "COL_QUELLE_BESCHREIBUNG" → Long (1-100)
  "TRENNZEICHEN_BIS" → String
  "TRENNZEICHEN_SLASH" → String
  "TRENNZEICHEN_COMMA" → String
```

### Mapping-Dictionary (CSV-Import)

```vba
Scripting.Dictionary:
  "Location ID" → Long (1-n, CSV-Spalten-Index)
  "Depth Top" → Long
  "Depth Base" → Long
  "Beschreibung" → Long
  "HatHeader" → Boolean
```

### CSV-Daten-Array

```vba
Variant (2D-Array):
  (Zeile, Spalte)
  Zeile: 1 To Anzahl_Zeilen
  Spalte: 1 To Anzahl_Spalten

Beispiel:
  csvDaten(1, 1) = "Location ID" (Header)
  csvDaten(2, 1) = "BH-101" (Daten)
```

---

## Fehlerbehandlung

### Strategie

**Ebene 1: Validierung (präventiv)**
- ConfigDialog: Input-Validierung vor Speichern
- ImportDialog: Spalten-Zuordnung prüfen
- ConfigManager: Settings-Validierung

**Ebene 2: Fallback (resilient)**
- Config.GetDynamic*(): Fallback auf Konstanten
- ConfigManager: Settings-Sheet automatisch erstellen

**Ebene 3: Fehlerbehandlung (reaktiv)**
- Try-Catch in allen Public Functions
- MsgBox mit verständlichen Fehlermeldungen
- Logging per Debug.Print

### Fehler-Szenarien

| Szenario | Behandlung |
|----------|------------|
| Settings-Sheet fehlt | Automatisch erstellen mit Defaults |
| ConfigManager nicht verfügbar | Fallback auf Config.bas Konstanten |
| CSV-Datei fehlerhaft | MsgBox mit Fehler, Import abbrechen |
| Spalten-Duplikate im Mapping | Validierung verhindert Import |
| Ungültige Spalten-Indizes | Validierung verhindert Speichern |

---

## Performance-Optimierung

### Cache-Mechanismus

**ConfigManager.bas:**
```vba
Private m_SettingsCache As Object

' Einmalig laden, dann aus Cache
Public Function GetSpalteBeschreibung() As Long
    If m_SettingsCache Is Nothing Then
        Set m_SettingsCache = LadeEinstellungen()
    End If
    GetSpalteBeschreibung = m_SettingsCache("COL_QUELLE_BESCHREIBUNG")
End Function
```

**Vorteil:** Settings-Sheet wird nur einmal pro Session gelesen

### Screen Updating

**ImportManager.bas:**
```vba
Application.ScreenUpdating = False
' ... Daten schreiben
Application.ScreenUpdating = True
```

**Vorteil:** Schnellere Schreiboperationen

---

## Sicherheit

### Eingabe-Validierung

- **Spalten-Indizes:** Nur 1-100
- **Trennzeichen:** Nicht leer
- **CSV-Spalten:** Keine Duplikate

### Sheet-Schutz

- **Settings-Sheet:** xlSheetVeryHidden (nur per VBA zugreifbar)
- **Quelle/Ziel:** Warnung vor Datenverlust

### Code-Injection-Schutz

- **CSV-Parser:** Nur Daten, keine Formeln
- **FileDialog:** Nur lokale Dateien

---

## Erweiterbarkeit

### Neue Einstellung hinzufügen

**Beispiel:** CSV-Trennzeichen konfigurierbar

1. **ConfigManager.bas:**
   ```vba
   ' In ErstelleSettingsSheet():
   ws.Cells(row, 1).Value = "CSV_TRENNZEICHEN"
   ws.Cells(row, 2).Value = ";"

   ' Neuer Getter:
   Public Function GetCSVTrennzeichen() As String
       If m_SettingsCache Is Nothing Then
           Set m_SettingsCache = LadeEinstellungen()
       End If
       GetCSVTrennzeichen = m_SettingsCache("CSV_TRENNZEICHEN")
   End Function
   ```

2. **ConfigDialog.frm:**
   - Neues TextBox: `txtCSVTrennzeichen`
   - In `LadeAktuelleEinstellungen()` laden
   - In `SpeichereEinstellungen()` speichern

3. **ImportManager.bas:**
   ```vba
   ' In LeseCSVDatei():
   spalten = Split(zeile, ConfigManager.GetCSVTrennzeichen())
   ```

---

## Testing-Strategie

### Unit Tests (manuell)

- **ConfigManager:** Laden, Speichern, Validieren
- **ImportManager:** CSV-Parse, Mapping
- **Config.GetDynamic*():** Fallback-Logik

### Integration Tests

- **Config-GUI → Settings-Sheet:** End-to-End
- **CSV-Import → Quelle-Sheet:** End-to-End
- **Settings → VerarbeiteBodendaten:** End-to-End

### Test-Dateien

- `test_import.csv` - Standard CSV
- `test_import_gemischt.csv` - Abweichende Spalten

---

## Deployment

### Checkliste

- [ ] Module exportieren (.bas-Dateien)
- [ ] UserForms erstellen (siehe USERFORM_ANLEITUNG.md)
- [ ] Code in UserForms einfügen
- [ ] Workbook speichern (.xlsm)
- [ ] Test: ZeigeEinstellungen
- [ ] Test: ImportiereCSV
- [ ] Test: VerarbeiteBodendaten mit neuen Settings

---

**Version:** 1.0
**Letzte Aktualisierung:** 2025-02-08
