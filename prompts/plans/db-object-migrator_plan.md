# Plan: Mehrere DB-Objekte in einem Scaffold

## Zusammenfassung
- Die DB-Verbindung, weird über `dbcontext.json` konfiguriert.
- Es gibt es Sourceverzeichnis "AccessExport", in dem die Access Exportdateien liegen
 -- Table_data und Table_defenitions
 -- LinkedTables
 -- Reports
 -- Forms
 -- Marcos
 -- Modules
 -- Queries
 -- ClassModules
- Ein Lauf erzeugt genau ein gemeinsames Blazor-Projekt mit gemeinsamer Navigation.
- Für jedes DB-Objekt wird eine eigene Feature-Seite, Dialoge, Service-/Model-/Entity-Code und ein eigener Menüeintrag erzeugt.

## Öffentliche Schnittstellen
- CLI:
  - DB-Objekte werden nicht per `--db-object` übergeben, sondern aus dem Verzeichnis A
  - CLI unterstützt nur noch technische Parameter wie `--output`, `--force`, `--help`.
  - Hilfe/Usage und Fehlermeldungen werden auf Konfigurationsbetrieb angepasst.
- `dbcontext.json`:
  - Enthält `connectionString`, optional `schema` und verpflichtend `dbObjects`.
  - `dbObjects` enthält eine Liste der zu scaffoldenden Tabellen/Views.
- Ausgabeziel:
  - Bei mehreren Objekten ist der Standard-Ausgabeordner `NeuesBlazorProjekt`, wenn `--output` nicht gesetzt ist.
  - Bei genau einem Objekt bleibt das bisherige Verhalten erhalten: Standardziel ist der Objekt-Unterordner.
- Generierte UI:
  - Navigation enthält `Home` plus einen Eintrag je DB-Objekt.
  - Jede generierte Seite bekommt ihre eigene Route auf Basis der jeweiligen Definition.

## Umsetzungsänderungen
- Laden und Definitionsaufbau:
  - `CommandArguments` enthält keine DB-Objekte mehr.
  - `DefinitionLoader` liest die Objektliste aus `dbcontext.json`, lädt Metadaten und erzeugt eine `ScaffoldDefinition` pro Objekt.
  - Der Lauf bricht bei doppelten Routen, doppelten Seitennamen oder doppelten Klassennamen mit klarer Fehlermeldung ab, statt still kollidierende Dateien zu erzeugen.
- Scaffolding:
  - `Scaffolder` arbeitet mit einer Definitionsliste und erzeugt gemeinsame Host-/Layout-Dateien nur einmal.
  - Objektbezogene Dateien werden pro Definition erzeugt:
    - DAL-Entities/Configurations
    - BLL-Models/Interfaces/Services
    - Seiten- und Dialog-Komponenten
  - Gemeinsame Dateien wie `DbContext`, `Program.cs`, `NavLayout`, `Home.razor` und `_Imports.razor` werden so erweitert, dass sie alle Features kennen.
  - Lookup-Entitäten/-Konfigurationen werden projektweit dedupliziert, damit gemeinsame Referenztabellen nicht mehrfach geschrieben werden.
- Templates:
  - `RenderNavLayout` rendert Menüeinträge aus allen Definitionen.
  - `RenderHomePage` zeigt eine Übersicht aller generierten Features mit Links auf deren Seiten.
  - `RenderBlazorProgram` registriert alle generierten Services.
  - `RenderTarifContext` enthält `DbSet<>`-Einträge und `ApplyConfiguration(...)` für alle Hauptobjekte, Views und deduplizierten Lookup-Objekte.
  - Die Layout-Komponenten müssen konsistent zwischen `LayoutComponentBase` und Wrapper-Komponenten getrennt sein. `MainLayout` bleibt Layout, `NavLayout` wird als normale Komponente mit `ChildContent` erzeugt.

## Aktuelles Vorgehen
- Reale Fehler immer gegen das generierte Projekt unter `publish/App` validieren, nicht nur gegen den Generator-Build.
- Generator anpassen, `publish` mit `--force` neu erzeugen und danach `publish/App` separat kompilieren.
- Bei Laufzeitfehlern zuerst die erzeugten Razor-Layouts und Komponentenpfade prüfen, danach die zugrunde liegenden Templates in `Program.cs` korrigieren.

## Zuletzt behoben
- `_Imports.razor` wird im tatsächlichen Razor-Wurzelordner `App/Web/Components` erzeugt, damit MudBlazor-Komponenten korrekt aufgelöst werden.
- Tabellen erzeugen keine unbenutzten zusätzlichen `*View`-Hilfsklassen mehr, damit echte DB-Views keine Dateien überschreiben.
- Doppelte normalisierte Spaltennamen werden zusammengeführt statt blind verworfen; bevorzugt werden Key- und nicht-nullable Varianten.
- `NavLayout` wird als Wrapper-Komponente mit `ChildContent` generiert, damit `MainLayout` keinen Laufzeitfehler wegen fehlender `ChildContent`-Property auslöst.
- `MainLayout` enthält die erforderlichen MudBlazor-Provider, und die Host-Komponenten werden ohne Prerendering im interaktiven Servermodus erzeugt, damit Startfehler bei `mudElementRef` vermieden werden.
- Die generierte App verwendet die ConnectionString-Konfiguration auch tatsächlich zur Laufzeit über `UseOracle(...)` statt einer InMemory-Datenbank.
- Der Host bindet zusätzlich `MudBlazor.min.js` ein, damit MudBlazor-Komponenten ihre benötigten JS-Interop-Funktionen finden.
- Die generierten NuGet-Versionen für Oracle EF und EF Core Relational müssen kompatibel zueinander sein, damit `TreatWarningsAsErrors` keine Package-Downgrades auslöst.
- Echte DB-Views müssen im generierten EF-Modell auf ihren realen View-Namen per `ToView(...)` gemappt werden, nicht auf die Basistabelle per `ToTable(...)`.

## Testplan
- `dotnet build Access2WebMigrator.csproj -v minimal`
- CLI:
  - Run ohne Parameter außer `--output`/`--force`
  - mehrere Objekte ohne `--output` erzeugen unter `publish`
- Ausgabe:
  - pro Objekt existieren eigene Page- und Dialog-Dateien
  - Navigation enthält genau einen Eintrag je Objekt
  - Home enthält Links auf alle erzeugten Routen
  - `Program.cs` und `DbContext.cs` referenzieren alle Features
- Negativfälle:
  - leeres oder fehlendes `dbObjects`
  - unbekanntes DB-Objekt in einer Mehrfachliste
  - Namenskollisionen bei Route/Klassenname/Dateiname
  - vorhandenes Zielverzeichnis ohne `--force`

## Annahmen
- Ein Mehrfachlauf erzeugt bewusst ein gemeinsames Projekt, nicht ein Projekt pro DB-Objekt.
- `Name=NeuesBlazorProjekt` wird als gewünschter Standardordnername `publish` interpretiert.
- Die sichtbaren Menütexte bleiben aus den automatisch abgeleiteten `FeatureNamePlural`-Werten erzeugt.
- Bei Einzelobjekt-Läufen bleibt das bestehende Verhalten soweit wie möglich unverändert.

## Plan: LinkedTables.txt als neue Source-Datei

### Analyseergebnis
- Quelle: `AccessExport/LinkedTables/LinkedTables.txt`
- Format je Block:
  - `LINKED TABLE: <AccessName>`
  - `SourceTableName: <Schema>.<TableOrView>`
  - `Connect: <ODBC-String>`
  - Trennlinie `---`
- Bestand (aktuell): 345 Linked Tables, davon 1 technische Systemtabelle (`__EFMigrationsHistory`).
- Relevante Schemas (Top): `dbo`, `mastr`, `xmastr`, `sap`, `bi` (plus kleinere Schemata).

### Zielbild
- `LinkedTables.txt` liefert die vollständige Objektliste für das Scaffolding.
- Pro gültigem Linked-Table-Eintrag wird genau ein Feature-Knoten aufgebaut.
- Aus jedem Knoten werden iterativ erzeugt:
  - Entity + EF-Konfiguration
  - Model + Service-Interface + Service
  - Page + Create/Edit-Dialog + optional Delete-Dialog
- Gemeinsame Artefakte (Navigation, `Program`, `DbContext`, Home) werden gesammelt und einmalig aktualisiert.

### Iterationsmodell (2-Phasen)
1. Parse/Normalize-Phase
- Datei blockweise lesen, nur bekannte Schlüssel verarbeiten.
- In `LinkedTableDefinition` normalisieren:
  - `AccessName`
  - `SourceSchema`
  - `SourceObjectName`
  - `SourceFullName`
  - `ConnectionAlias` (aus `Connect` nur technisch extrahieren, keine Secrets persistieren)
- Filtern:
  - Systemobjekte (`__*`, `MSys*`, `USys*`) verwerfen
  - unvollständige Blöcke (fehlende Namen) als Fehlerliste sammeln
- Kollisionen früh erkennen:
  - doppelte `AccessName`
  - doppelte normalisierte Klassennamen
  - doppelte Routen

2. Build/Generate-Phase
- Für jede validierte Definition `ScaffoldDefinition` aufbauen.
- In fester Reihenfolge generieren:
  - DAL (`Entities`, `Configurations`)
  - BLL (`Models`, `I<Feature>Service`, `<Feature>Service`)
  - UI (`<Feature>Page`, `<Feature>EditDialog`, `<Feature>CreateDialog`)
- Danach einmalig projektweit:
  - Service-Registrierungen in `Program`
  - `DbSet<>` + `ApplyConfiguration` in `DbContext`
  - Menüeinträge + Home-Links

### Benennungs- und Mapping-Regeln
- Primärname im Code aus `AccessName`; SQL-Mapping immer auf `SourceTableName`.
- Schema bleibt erhalten (`ToTable`/`ToView` mit korrektem Schema).
- Suffixe bereinigen für stabile Typnamen (z. B. `_ORG`, gemischte Trennzeichen), aber SQL-Name unverändert.
- Bei Namenskonflikten deterministische Auflösung:
  - bevorzugt `<Schema><Name>` als Typpräfix
  - andernfalls Lauf mit klarer Fehlermeldung abbrechen.

### Umsetzungsschritte
1. Neue Parser-Komponente `LinkedTablesDefinitionLoader` einführen.
2. Bestehenden `DefinitionLoader` so erweitern, dass `LinkedTables.txt` als Objektquelle priorisiert wird.
3. Gemeinsames Zielmodell (`ScaffoldDefinition`) um `AccessName` + `SourceFullName` schärfen.
4. Kollisionserkennung zentral vor der Dateigenerierung ausführen (Fail-fast).
5. Generator-Pipeline auf Definitionsliste aus `LinkedTables` umstellen.
6. Templates für Services/Pages/Dialoge auf konsistente Naming-Strategie anpassen.
7. Navigations- und Host-Templates für große Objektmengen robust halten (keine doppelten Einträge).

### Validierung
- Parser-Tests:
  - Standardblock
  - fehlende Felder
  - unbekannte Zeilen
  - Systemtabellenfilter
  - Kollisionen
- Integrations-Checks:
  - Mehrfachlauf mit voller Datei erzeugt konsistentes Projekt
  - Build des Generators
  - Build des generierten Projekts
  - Stichprobe: je Schema mindestens ein Objekt erzeugt und routbar

### Abgrenzung für die erste Iteration
- Keine automatische Interpretation von Access-Formularen/Reports in dieser Stufe.
- `Connect` wird nur zur technischen Gruppierung/Diagnose genutzt, nicht zur dynamischen Verbindungsumschaltung.

## Ergänzung: SQL Server zusätzlich zu Oracle

### Ziel
- Metadaten- und Codegenerierung müssen für Oracle und SQL Server funktionieren.
- `LinkedTables.txt` deutet auf SQL-Server-Quellen hin und wird entsprechend priorisiert.

### Provider-Erkennung
- In `dbcontext.json` ein explizites Feld `provider` verwenden (`Oracle` | `SqlServer`).
- Fallback, falls `provider` fehlt:
  - Oracle-Connection-Pattern => `Oracle`
  - SQL-Server/ODBC-Pattern => `SqlServer`
- Bei nicht eindeutigem Provider: Lauf mit klarer Fehlermeldung abbrechen.

### Metadatenzugriff je Provider
- Oracle:
  - bestehende Oracle-Metadatenlogik beibehalten.
- SQL Server:
  - Spalten, PK/FK, Nullability, Länge/Präzision über `INFORMATION_SCHEMA` + `sys.*` auslesen.
  - Tabellen vs. Views sauber unterscheiden (`sys.tables`, `sys.views`).
  - Schema/Objekt exakt aus `SourceTableName` übernehmen.

### Typmapping (zusätzlich zu Oracle)
- SQL-Server-Typen nach C# mappen, u. a.:
  - `bit -> bool`
  - `uniqueidentifier -> Guid`
  - `datetime|datetime2|smalldatetime -> DateTime`
  - `date -> DateOnly` (falls Projektstandard) sonst `DateTime`
  - `time -> TimeSpan`
  - `decimal|numeric|money -> decimal`
  - `varbinary|binary|image -> byte[]`
- Nullable-Mapping strikt aus DB-Nullability ableiten.

### Generierter EF-Host
- Provider-spezifische Registrierung:
  - Oracle => `UseOracle(...)`
  - SQL Server => `UseSqlServer(...)`
- Provider-NuGets nur bedarfsgerecht referenzieren, um unnötige Konflikte zu vermeiden.

### SQL-Dialekt- und Identifier-Regeln
- Identifier-Quoting und Case-Verhalten provider-spezifisch behandeln.
- Keine Oracle-spezifischen Annahmen (z. B. Uppercase-Normalisierung) auf SQL Server anwenden.
- Views weiterhin mit `ToView(...)`, Tabellen mit `ToTable(...)`.

### Zusätzliche Validierung
- Für beide Provider mindestens ein End-to-End-Scaffold + Build des generierten Projekts.
- SQL-Server-spezifische Testfälle:
  - Schema ungleich `dbo`
  - `uniqueidentifier`, `bit`, `varbinary`, `datetime2`
  - Objektname mit Unterstrich/Mischcase
