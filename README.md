# Bodenmapping VBA Makro

Automatisierte Verarbeitung von Bodenbeschreibungen in Excel mittels VBA.

## Schnellstart

### 1. Installation (5 Minuten)

1. **Öffnen Sie** `OpenGroundCSV_Mapping.xlsm`
2. **Aktivieren Sie** Makros (falls gefragt)
3. **Drücken Sie** `Alt + F11` (VBA-Editor öffnen)
4. **Importieren Sie** die Module:
   - `Datei` → `Datei importieren` (oder `Strg + M`)
   - Wählen Sie nacheinander:
     - `BodenMappingProcessor.bas`
     - `Config.bas`
     - `TestHelpers.bas`
5. **Schließen Sie** den VBA-Editor

### 2. Beispieldaten erstellen (1 Minute)

```
Alt + F8 → "ErstelleBeispielMapping" → Ausführen
Alt + F8 → "ErstelleTestdaten" → Ausführen
```

Dies erstellt:
- Eine Beispiel-Mapping-Tabelle im Sheet "Mapping"
- Testdaten im Sheet "Quelle"

### 3. Verarbeitung starten

```
Alt + F8 → "VerarbeiteBodendaten" → Ausführen
```

Das Ergebnis erscheint im Sheet "Ziel".

## Dateien

| Datei | Beschreibung |
|-------|--------------|
| `BodenMappingProcessor.bas` | Hauptmodul mit Verarbeitungslogik |
| `Config.bas` | Konfiguration und Konstanten |
| `TestHelpers.bas` | Test- und Hilfsfunktionen |
| `ANLEITUNG.md` | Ausführliche Dokumentation (LESEN!) |
| `README.md` | Diese Datei |

## Verfügbare Makros

| Makro | Beschreibung |
|-------|--------------|
| `VerarbeiteBodendaten` | **Hauptprozedur** - Verarbeitet alle Daten |
| `ErstelleBeispielMapping` | Erstellt Beispiel-Mapping-Tabelle |
| `ErstelleTestdaten` | Erstellt Testdaten im Quelle-Sheet |
| `ValidiereAlles` | Prüft Konfiguration auf Fehler |
| `ZeigeStatistiken` | Zeigt Mapping-Statistiken |
| `ExportiereZielAlsCSV` | Exportiert Ergebnis als CSV |
| `BereinigeZielSheet` | Löscht Ziel-Daten (behält Header) |
| `DebugBeschreibung` | Testet Zerlegung einer Beschreibung |

## Workflow

```
1. CSV-Daten → Sheet "Quelle"
2. Mapping-Regeln → Sheet "Mapping"
3. Makro ausführen → VerarbeiteBodendaten
4. Ergebnis → Sheet "Ziel"
5. Optional: Export als CSV
```

## Struktur

### Sheet: Quelle
```
┌─────────────┬───────────┬────────────┬──────────────────────────┐
│ Location ID │ Depth Top │ Depth Base │ Beschreibung             │
├─────────────┼───────────┼────────────┼──────────────────────────┤
│ BK 10       │ 0         │ 1          │ Sand, kiesig, feucht     │
│ BK 10       │ 1         │ 5          │ Ton bis Schluff, nass    │
└─────────────┴───────────┴────────────┴──────────────────────────┘
```

### Sheet: Mapping
```
┌─────────────────┬───────────┬──────┬──────┬───────────────────┐
│ Begriff         │ Kategorie │ Rang │ Code │ Zielgruppe        │
├─────────────────┼───────────┼──────┼──────┼───────────────────┤
│ kalkhaltig      │ Kalkgehalt│ 2    │ ca   │ Carbonate Content │
│ feucht          │ Feuchte   │ 2    │ mo   │ Moisture          │
│ Sand            │ Bodenart  │ 1    │ S    │ Primary Soil      │
└─────────────────┴───────────┴──────┴──────┴───────────────────┘
```

### Sheet: Ziel
```
┌─────────┬──────────┬────────┬────────────┬──────────┬──────────┐
│Location │ Depth    │ Depth  │ Primary    │ Moisture │ Carbonate│
│ID       │ Top      │ Base   │ Soil 1     │ 1        │ Content 1│
├─────────┼──────────┼────────┼────────────┼──────────┼──────────┤
│ BK 10   │ 0        │ 1      │ S          │ mo       │ ca       │
└─────────┴──────────┴────────┴────────────┴──────────┴──────────┘
```

## Textzerlegung

Die Beschreibung wird an folgenden Trennzeichen aufgeteilt:
- **`,`** Komma
- **` bis `** (mit Leerzeichen)
- **`/`** Schrägstrich

**Beispiel:**
```
"Sand, kiesig/tonig bis feucht"
→ ["Sand", "kiesig", "tonig", "feucht"]
```

## Mapping-Logik

1. **Suche:** Jeder Begriff wird in Mapping-Tabelle gesucht (case-insensitive)
2. **Gruppierung:** Nach Zielgruppe gruppieren
3. **Sortierung:** Innerhalb Zielgruppe nach Rang sortieren
4. **Zuordnung:** In nummerierte Zielspalten schreiben

### Spezialfall: Secondary Soil

Verwendet Spaltennamen: `1a`, `1b`, `2a`, `2b`, `3a`, `3b`, ...

## Anpassung

### Spalten in Quelle ändern

In `Config.bas` anpassen:
```vba
Public Const COL_QUELLE_BESCHREIBUNG As Long = 4  ' Spalte D
```

### Neue Trennzeichen

In `BodenMappingProcessor.bas` → Funktion `ZerlegeBeschreibung`:
```vba
temp = Replace(temp, " und ", ";")  ' Hinzufügen
```

### Neue Zielgruppe

1. Spalten im Ziel-Sheet hinzufügen (z.B. `Neue Gruppe 1`, `Neue Gruppe 2`)
2. Einträge in Mapping-Tabelle mit Zielgruppe = `"Neue Gruppe"`

## Fehlerbehebung

### Problem: "Index außerhalb des gültigen Bereichs"
**Lösung:** Sheets überprüfen - müssen heißen: "Quelle", "Mapping", "Ziel"

### Problem: Begriffe werden nicht gefunden
**Lösung:** Leerzeichen/Tippfehler prüfen, Mapping-Tabelle validieren

### Problem: Spalten fehlen
**Lösung:** Ziel-Sheet um benötigte Spalten erweitern

### Validierung ausführen:
```
Alt + F8 → "ValidiereAlles" → Ausführen
```

## Wichtige Hinweise

⚠️ **Backup:** Erstellen Sie vor Verarbeitung eine Sicherungskopie!

⚠️ **Überschreiben:** Das Ziel-Sheet wird bei jeder Verarbeitung neu befüllt

✅ **Testmodus:** Nutzen Sie die Test-Funktionen bei neuen Daten

✅ **Validierung:** Prüfen Sie die Mapping-Tabelle vor Verarbeitung

## Performance

- **< 100 Zeilen:** < 1 Sekunde
- **100-1000 Zeilen:** 1-5 Sekunden
- **> 1000 Zeilen:** 5-30 Sekunden

Während der Verarbeitung:
- Bildschirm-Aktualisierung ist deaktiviert
- Excel reagiert nicht (normal)
- Am Ende erscheint Erfolgsmeldung

## Erweiterte Nutzung

### Debug-Modus

Im VBA-Editor:
```vba
Debug.Print "Ausgabe"  ' Ausgabe im Immediate Window (Strg+G)
```

### Stapelverarbeitung

Mehrere CSV-Dateien nacheinander:
1. CSV 1 in Quelle laden → Verarbeiten → Ziel exportieren
2. CSV 2 in Quelle laden → Verarbeiten → Ziel exportieren
3. ...

### Automatisierung

Makro per Schaltfläche starten:
1. `Entwicklertools` → `Einfügen` → `Schaltfläche`
2. Makro `VerarbeiteBodendaten` zuweisen

## Dokumentation

📖 **Vollständige Anleitung:** `ANLEITUNG.md` (30+ Seiten)

Enthält:
- Detaillierte Installationsanleitung
- Alle Funktionen erklärt
- Beispiele und Screenshots
- Erweiterte Anpassungen
- Fehlerbehebung

## Support

1. **Dokumentation lesen:** `ANLEITUNG.md`
2. **Code-Kommentare:** Im VBA-Editor
3. **Validierung:** `ValidiereAlles` ausführen
4. **Test:** Mit kleinen Datenmengen testen

## Version

**Version:** 1.0
**Datum:** 2026-02-08
**Autor:** Claude (Anthropic)
**Sprache:** VBA (Visual Basic for Applications)
**Excel-Version:** Office 2016+ (Windows)

## Lizenz

Dieses Projekt wurde von Claude (Anthropic) erstellt und kann frei verwendet und angepasst werden.

---

**Viel Erfolg bei der Verarbeitung Ihrer Bodendaten! 🌍**
