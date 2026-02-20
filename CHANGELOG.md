# Changelog - Config-GUI und Import-Modul

## [1.1.0] - 2026-02-20

### ✨ Neue Features

#### Common Name Spezialbehandlung
- Auffüllung wird jetzt in "Common Name" statt "Primary Soil" gespeichert
- Code "A" für Auffüllung (statt "F")
- Spezialbehandlung in `SchreibeInZielgruppe()` - nur eine Spalte, keine Nummerierung
- **Wichtig:** Mapping-Tabelle muss angepasst werden (Zielgruppe: Primary Soil → Common Name)

#### Felsarten-Marker (g=, h=, o=)
- Neue Funktion `BehandleFelsartenMarker()` in BodenMappingProcessor.bas
- Erkennt Marker wie "g=", "h=", "o=" im Legend Code
- Alles ab dem Marker wird als zusammenhängender Text behandelt
- Wird direkt in Remarks geschrieben (NICHT weiter zerlegt)
- **Konfigurierbar:** Marker-Liste in Config.bas (`FELSARTEN_MARKER`)
- Verhindert, dass Felsarten-Namen (z.B. "Kalkstein", "Quarzit") fälschlicherweise als Bodenarten gemappt werden

#### Type-Spalte automatisch befüllen
- Type-Spalte wird automatisch auf "Rock" oder "Soil" gesetzt
- Basiert auf der Kategorie der ersten Primary Soil:
  - Kategorie = "Felsart" → Type = "Rock"
  - Kategorie = "Bodenart" → Type = "Soil"
- **Wichtig:** Mapping-Tabelle muss Kategorie "Felsart" für Felsarten enthalten

### 🔄 Geändert

#### Config.bas
- Hinzugefügt: `FELSARTEN_MARKER = "g=;h=;o="` (Konstante)
- Hinzugefügt: `GetFelsartenMarker()` - gibt Array der Marker zurück

#### BodenMappingProcessor.bas
- Hinzugefügt: `BehandleFelsartenMarker()` - extrahiert Marker-Text
- Geändert: `ZerlegeBeschreibung()` - neuer ByRef-Parameter `remarksExtra`
- Geändert: `SchreibeInZielgruppe()` - Spezialbehandlung für "Common Name"
- Geändert: `VerarbeiteZeile()` - Type-Spalte setzen + Remarks erweitert

### 📦 Geänderte Dateien

- `Config.bas` - +2 neue Definitionen (Konstante + Funktion)
- `BodenMappingProcessor.bas` - +3 neue Funktionen, +2 angepasste Funktionen

### 🎯 Migration

**Mapping-Tabelle anpassen:**
1. Auffüllung/Auffuellung:
   - Zielgruppe: `Primary Soil` → `Common Name`
   - Code: `F` → `A`

2. Felsarten (Sandstein, Kalkstein, Granit, etc.):
   - Kategorie: `Felsart` (statt "Bodenart")
   - Zielgruppe: `Primary Soil` (bleibt)

3. Bodenarten (Sand, Ton, Kies, etc.):
   - Kategorie: `Bodenart` (bleibt)
   - Zielgruppe: `Primary Soil` (bleibt)

**Code-Änderungen:**
- Keine manuellen Änderungen nötig - Code ist fertig implementiert

### 🧪 Test-Beispiele

**Beispiel 1: Felsarten-Marker**
```
Input:  "Sand, schwach kiesig, g= Sandstein, Kalkstein, Quarzit"
Output:
  Primary Soil 1 = S
  Secondary Soil 1a = (schwach kiesig)
  Remarks = "g= Sandstein, Kalkstein, Quarzit"
  Type = Soil
```

**Beispiel 2: Auffüllung**
```
Input:  "Auffuellung (Sand, Kies), grau"
Output:
  Common Name = A
  Primary Soil 1 = S
  Primary Soil 2 = G
  Colour 1 = gr
  Type = Soil
```

**Beispiel 3: Felsart als Primary Soil**
```
Input:  "Sandstein, verwittert, grau"
Output:
  Primary Soil 1 = SDST
  Weathering 1 = (verwittert)
  Colour 1 = gr
  Type = Rock
```

### 📊 Statistik

| Metrik | Wert |
|--------|------|
| Neue Code-Zeilen | ~80 |
| Geänderte Funktionen | 4 |
| Neue Funktionen | 1 |
| Neue Konstanten | 1 |

---

## [1.0.0] - 2025-02-08

### ✨ Neue Features

#### Config-GUI (Einstellungen-Dialog)
- Grafische Oberfläche zur Konfiguration von Spalten-Indizes
- Trennzeichen-Konfiguration (bis, /, ,)
- Persistente Speicherung in verstecktem Settings-Sheet
- Validierung der Eingaben
- "Standard wiederherstellen" Button

#### CSV-Import-Modul
- FileDialog zur Datei-Auswahl (CSV, TXT, Alle Dateien)
- CSV-Parser mit Semikolon-Trennzeichen
- Spalten-Mapping-Dialog mit Vorschau (erste 5 Zeilen)
- Flexible Spalten-Zuordnung
- Option: "CSV hat Header-Zeile"
- Automatisches Schreiben ins Quelle-Sheet

#### Persistente Einstellungs-Verwaltung
- ConfigManager.bas mit Settings-Verwaltung
- Verstecktes Settings-Sheet (xlSheetVeryHidden)
- Cache-Mechanismus für Performance
- Automatische Erstellung bei erstem Start
- Fallback auf Config.bas Konstanten

### 🔄 Geändert

#### Config.bas
- Hinzugefügt: 7 Dynamic Getter-Funktionen
  - `GetDynamicColLocationID()`
  - `GetDynamicColDepthTop()`
  - `GetDynamicColDepthBase()`
  - `GetDynamicColBeschreibung()`
  - `GetDynamicTrennzeichenBis()`
  - `GetDynamicTrennzeichenSlash()`
  - `GetDynamicTrennzeichenComma()`
- Rückwärtskompatibel: Konstanten bleiben bestehen

#### BodenMappingProcessor.bas
- Zeile 73: `COL_QUELLE_BESCHREIBUNG` → `GetDynamicColBeschreibung()`
- Zeile 258-260: Spalten-Zugriff dynamisch
- Zeile 315-317: Trennzeichen dynamisch

### 📦 Neue Dateien

#### VBA-Module
- `ConfigManager.bas` - Einstellungs-Verwaltung (~250 Zeilen)
- `ImportManager.bas` - CSV-Import-Logik (~180 Zeilen)
- `Makros.bas` - Öffentliche Makro-Aufrufe (~25 Zeilen)

#### UserForms
- `ConfigDialog.frm` - Einstellungen-Dialog (Code: ~120 Zeilen)
- `ImportDialog.frm` - Import-Dialog (Code: ~140 Zeilen)

#### Dokumentation
- `USERFORM_ANLEITUNG.md` - UserForm-Erstellungs-Anleitung
- `IMPLEMENTATION.md` - Technische Implementierungs-Details
- `README_CONFIG_IMPORT.md` - Quick Start Guide
- `CHANGELOG.md` - Diese Datei

#### Testdateien
- `test_import.csv` - Standard CSV-Testdatei
- `test_import_gemischt.csv` - CSV mit abweichender Spalten-Reihenfolge

### 🔧 Technische Änderungen

#### Neue Komponenten
- Settings-Sheet mit Key-Value-Struktur
- Dictionary-basierte Settings-Verwaltung
- FileDialog-Integration
- CSV-Parser (Semikolon, Unicode)

#### Architektur
- Modular: ConfigManager → Config → BodenMappingProcessor
- Cache-Pattern für Settings
- Fallback-Mechanismus für Kompatibilität
- Validierungs-Layer

### 🐛 Bugfixes
- Keine (Neu-Implementierung)

### ⚠️ Breaking Changes
- Keine - Vollständig rückwärtskompatibel

### 📊 Statistik

| Metrik | Wert |
|--------|------|
| Neue Code-Zeilen | 715 |
| Geänderte Zeilen | 20 |
| Neue Funktionen | 32 |
| Neue Module | 5 |
| Neue UserForms | 2 |

### 🎯 Migration

**Alte Workbooks:**
- Funktionieren ohne Änderungen weiter
- Settings-Sheet wird automatisch erstellt bei erster Verwendung

**Neue Features nutzen:**
1. Module importieren (ConfigManager, ImportManager, Makros)
2. Config.bas und BodenMappingProcessor.bas aktualisieren
3. UserForms erstellen (siehe USERFORM_ANLEITUNG.md)

### 📝 Bekannte Einschränkungen

- UserForm-Layouts müssen manuell erstellt werden (keine automatische Generation)
- CSV-Trennzeichen fest auf Semikolon (kann erweitert werden)
- Keine Unterstützung für Quoted Strings in CSV (z.B. "Wert, mit Komma")

### 🔮 Geplante Features (Optional)

- [ ] Progress-Bar während Import
- [ ] CSV-Trennzeichen wählbar (Komma, Semikolon, Tab)
- [ ] Quoted-Strings-Support in CSV
- [ ] Fehler-Log bei Import-Fehlern
- [ ] Mehrere CSVs gleichzeitig importieren
- [ ] Mapping-Profile speichern ("Profil A", "Profil B")

---

## Versionshistorie

### [1.0.0] - 2025-02-08
- Initial Release
- Config-GUI implementiert
- CSV-Import implementiert
- Persistente Einstellungen
- Vollständige Dokumentation

---

**Nächste Version:** 1.1.0 (geplant)
**Fokus:** UserForm-Template, erweiterte CSV-Optionen
