# OpenGround VBA Makro - Core Version

## Übersicht

Dies ist die **Core-Version** des OpenGround VBA Makros - eine vereinfachte Variante **ohne GUI-Interface**.

## Was wurde entfernt?

Diese Version enthält **keine** grafischen Benutzeroberflächen (UserForms) oder Import-Funktionen:

### Entfernte Komponenten:
- ❌ **ConfigDialog.frm** - Einstellungs-Dialog (GUI)
- ❌ **ImportDialog.frm** - CSV-Import-Dialog (GUI)
- ❌ **ConfigManager.bas** - Persistente Einstellungs-Verwaltung
- ❌ **ImportManager.bas** - CSV-Import-Logik
- ❌ **Makros.bas** - Entry Points für Dialoge (ZeigeEinstellungen, ImportiereCSV)
- ❌ **Settings-Sheet** - Versteckte Einstellungs-Speicherung
- ❌ **Dynamic Getters** in Config.bas (GetDynamic*() Funktionen)

### Entfernte Dokumentation:
- ❌ **README_CONFIG_IMPORT.md** - Config-GUI und Import-Anleitung
- ❌ **USERFORM_ANLEITUNG.md** - UserForm-Erstellungs-Anleitung

## Was ist enthalten?

Diese Version konzentriert sich auf die **Kern-Funktionalität** des Mappings:

### Enthaltene Module:
- ✅ **BodenMappingProcessor.bas** - Haupt-Verarbeitungslogik
- ✅ **Config.bas** - Konfiguration (nur Konstanten)
- ✅ **TestHelpers.bas** - Test-Utilities

### Enthaltene Dateien:
- ✅ **OpenGroundCSV_Mapping.xlsm** - Excel-Arbeitsmappe
- ✅ **Field Geological Descriptions.csv** - Mapping-Tabelle
- ✅ Alle Test-CSV-Dateien

### Enthaltene Dokumentation:
- ✅ **CLAUDE.md** - Projekt-Dokumentation (angepasst)
- ✅ **ARCHITECTURE.md** - System-Architektur
- ✅ **IMPLEMENTATION.md** - Implementierungs-Details
- ✅ **CHANGELOG.md** - Versions-Historie
- ✅ **SUMMARY.md** - Projekt-Übersicht
- ✅ **ANLEITUNG.md** - Nutzungs-Anleitung
- ✅ **SESSION_2026-02-20.md** - Session-Log

## Unterschiede zur Vollversion

| Feature | Vollversion | Core-Version |
|---------|-------------|--------------|
| Mapping-Verarbeitung | ✅ | ✅ |
| Konstanten-basierte Config | ✅ | ✅ |
| GUI-Einstellungen | ✅ | ❌ |
| CSV-Import-Dialog | ✅ | ❌ |
| Persistente Settings | ✅ | ❌ |
| Dynamic Getters | ✅ | ❌ |

## Konfiguration

**Wichtig:** Da es keine GUI gibt, müssen Einstellungen **direkt im Code** angepasst werden:

### Spalten-Indizes ändern

Öffne `Config.bas` im VBA-Editor und ändere die Konstanten:

```vba
' Spalten-Indizes in Quelle-Sheet (anpassen nach Bedarf)
Public Const COL_QUELLE_LOCATION_ID As Long = 1  ' Spalte A
Public Const COL_QUELLE_DEPTH_TOP As Long = 2    ' Spalte B
Public Const COL_QUELLE_DEPTH_BASE As Long = 3   ' Spalte C
Public Const COL_QUELLE_BESCHREIBUNG As Long = 4 ' Spalte D (Legend Code)
```

**Beispiel:** Legend Code ist in Spalte E statt D?
```vba
Public Const COL_QUELLE_BESCHREIBUNG As Long = 5 ' Spalte E
```

### Trennzeichen ändern

Ebenfalls in `Config.bas`:

```vba
' Trennzeichen für Beschreibungen
Public Const TRENNZEICHEN_BIS As String = " bis "
Public Const TRENNZEICHEN_SLASH As String = "/"
Public Const TRENNZEICHEN_COMMA As String = ","
```

**Beispiel:** Beschreibungen nutzen " und " statt ", "?
```vba
Public Const TRENNZEICHEN_COMMA As String = " und "
```

## Verwendung

### 1. Daten vorbereiten

Füge deine Bohrdaten ins **Quelle-Sheet** ein:

```
Location ID | Depth Top | Depth Base | Legend Code
------------|-----------|------------|----------------------------------
BH-101      | 0.0       | 1.5        | Sand, kiesig, braun-grau, feucht
BH-102      | 1.5       | 3.0        | Ton, fest, grau
```

### 2. Mapping-Tabelle prüfen

Stelle sicher, dass alle Begriffe im **Mapping-Sheet** vorhanden sind.

### 3. Verarbeitung starten

```
Alt + F8 → VerarbeiteBodendaten → Ausführen
```

### 4. Ergebnis prüfen

Überprüfe das **Ziel-Sheet** auf gemappte Daten.

## CSV-Import (manuell)

Da es keinen Import-Dialog gibt, muss CSV-Import **manuell** erfolgen:

1. CSV-Datei in Excel öffnen
2. Daten kopieren
3. In Quelle-Sheet einfügen
4. Spalten-Reihenfolge ggf. anpassen

**Tipp:** Für häufige Imports kannst du ein eigenes VBA-Makro schreiben oder die Vollversion verwenden.

## Vorteile der Core-Version

- ✅ **Einfacher Aufbau** - Nur Kern-Funktionen, kein GUI-Overhead
- ✅ **Schnelle Einrichtung** - Keine UserForms erstellen nötig
- ✅ **Weniger Fehlerquellen** - Weniger Code = weniger Bugs
- ✅ **Leicht wartbar** - Übersichtliche Codebasis
- ✅ **Performant** - Keine Settings-Sheet-Zugriffe

## Wann solltest du die Vollversion nutzen?

Nutze die **Vollversion** (mit Interface), wenn du:

- ❓ Häufig Spalten-Indizes ändern musst
- ❓ Regelmäßig CSV-Dateien mit unterschiedlichen Strukturen importierst
- ❓ Mehrere Personen mit dem Tool arbeiten (GUI einfacher als Code-Anpassungen)
- ❓ Persistente Einstellungen brauchst (Workbook neu öffnen = Settings bleiben)

Nutze die **Core-Version**, wenn du:

- ✅ Feste Spalten-Struktur hast (keine Änderungen nötig)
- ✅ Daten manuell vorbereitest (kein CSV-Import)
- ✅ Mit VBA vertraut bist (Code-Anpassungen sind OK)
- ✅ Einfachheit bevorzugst (minimale Komplexität)

## Technische Details

### Code-Änderungen gegenüber Vollversion

**Config.bas:**
- ❌ Entfernt: `GetDynamicColLocationID()` (und alle anderen GetDynamic*() Funktionen)
- ✅ Behalten: Alle Public Const Deklarationen

**BodenMappingProcessor.bas:**
- ❌ Entfernt: Aufrufe von `Config.GetDynamic*()`
- ✅ Ersetzt durch: Direkte Verwendung von `Config.COL_*` Konstanten

**Beispiel:**
```vba
' Vollversion:
beschreibung = Trim(wsQuelle.Cells(i, Config.GetDynamicColBeschreibung()).Value)

' Core-Version:
beschreibung = Trim(wsQuelle.Cells(i, Config.COL_QUELLE_BESCHREIBUNG).Value)
```

## Migration zur Vollversion

Falls du später zur Vollversion wechseln möchtest:

1. Importiere die fehlenden Module (ConfigManager, ImportManager, Makros)
2. Erstelle die UserForms (ConfigDialog, ImportDialog)
3. Aktiviere Dynamic Getters in Config.bas
4. Passe BodenMappingProcessor.bas an (GetDynamic*() statt COL_*)

**Tipp:** Behalte beide Versionen parallel, dann kannst du je nach Bedarf wechseln.

## Support

Bei Fragen zur Core-Version:

1. **CLAUDE.md** lesen - Vollständige Dokumentation
2. **IMPLEMENTATION.md** lesen - Technische Details
3. **ANLEITUNG.md** lesen - Nutzungs-Anleitung

## Lizenz

Siehe Haupt-Projekt.

---

**Version:** Core 1.1.0
**Basis:** OpenGround VBA Makro v1.1.0
**Letzte Aktualisierung:** 2026-02-20
**Erstellt von:** Claude (Anthropic)
