using System.Data;
using System.Globalization;
using System.Text;
using System.Text.Json;
using System.Text.Json.Serialization;
using System.Text.RegularExpressions;
using Microsoft.Data.SqlClient;
using Oracle.ManagedDataAccess.Client;

/*
 dotnet run --project Access2WebMigrator.csproj -- --access-db-path "C:\path\file.accdb"
 */
CommandArguments arguments;
try
{
    arguments = CommandArguments.Parse(args);
    AppLog.SetDebugEnabled(arguments.Debug);
    AppLog.Info($"Start in {Environment.CurrentDirectory}");
    AppLog.Info($"Argumente: {(args.Length == 0 ? "<keine>" : string.Join(' ', args))}");
}
catch (Exception exception)
{
    AppLog.Error("Fehler beim Parsen der Argumente.", exception);
    return 1;
}

if (arguments.ShowHelp)
{
    PrintHelp();
    return 0;
}

if (arguments.CheckConnection)
{
    return await ConnectionChecker.RunAsync();
}

var stepBar = new ProcessStepBar();

var hasAccessDbPath = !string.IsNullOrWhiteSpace(arguments.AccessDbPath);
stepBar.Section("1. Access DB");
if (hasAccessDbPath)
{
    if (!OperatingSystem.IsWindows())
    {
        AppLog.Error("Der Access-Export ist nur unter Windows verfuegbar.");
        return 1;
    }

    if (string.IsNullOrWhiteSpace(arguments.AccessDbPath))
    {
        stepBar.StartAction(" -- verifiziert, Datei existiert");
        stepBar.CompleteAction("fehler");
        AppLog.Error("Fuer den Access-Export fehlt --access-db-path.");
        return 1;
    }

    stepBar.StartAction(" -- verifiziert, Datei existiert");
    if (!File.Exists(Path.GetFullPath(arguments.AccessDbPath)))
    {
        stepBar.CompleteAction("fehler");
        AppLog.Error($"Access-Datei nicht gefunden: {arguments.AccessDbPath}");
        return 1;
    }

    stepBar.CompleteAction();
    stepBar.StartAction(" -- DB starten und auslesen");
    AccessExporter.TableProgressReporter = tableName => stepBar.UpdateActionSuffix($"-> Tabelle: {tableName}");
    var exportResult = AccessExporter.Run(arguments);
    AccessExporter.TableProgressReporter = null;
    stepBar.CompleteAction(exportResult.Success ? "ok" : "fehler");
    if (!exportResult.Success)
    {
        return 1;
    }

    AppLog.Info("Access-Export abgeschlossen. Fahre mit Strukturerzeugung fort.");
    Console.WriteLine();
    Console.WriteLine("  - Access-Export erfolgreich");
    Console.WriteLine($"    Ausgabe: {exportResult.OutputPath}");
}
else
{
    stepBar.SkipAction(" -- verifiziert, Datei existiert");
    stepBar.SkipAction(" -- DB starten und auslesen");
}

LoadedDefinitions loadedDefinitions;
try
{
    AppLog.Info("Lade Konfiguration und DB-Definitionen.");
    stepBar.Section("2. Tabellen API erstellen");
    stepBar.StartAction(" -- LinkedTables und Metadaten laden");
    DefinitionLoader.ObjectProgressReporter = dbObjectName => stepBar.UpdateActionSuffix($"-> Tabelle: {dbObjectName}");
    try
    {
        loadedDefinitions = await DefinitionLoader.LoadAsync(arguments);
    }
    finally
    {
        DefinitionLoader.ObjectProgressReporter = null;
    }

    stepBar.CompleteAction();
    AppLog.Info($"Definitionen geladen: {loadedDefinitions.Definitions.Count}");
}
catch (Exception exception)
{
    AppLog.Error("Fehler beim Laden der Konfiguration oder DB-Metadaten.", exception);
    return 1;
}

if (!string.IsNullOrWhiteSpace(arguments.OutputPath))
{
    AppLog.Info("--output wurde uebergeben, wird aber ignoriert. Ausgabe erfolgt immer nach ./publish.");
}

var outputRoot = Path.GetFullPath(Path.Combine(Environment.CurrentDirectory, "publish"));
AppLog.Info($"Ausgabeordner: {outputRoot}");

if (Directory.Exists(outputRoot) && !arguments.Force)
{
    AppLog.Error($"Ausgabeverzeichnis existiert bereits: {outputRoot}");
    AppLog.Error("Mit --force kann das Verzeichnis neu beschrieben werden.");
    return 1;
}

if (Directory.Exists(outputRoot) && arguments.Force)
{
    AppLog.Info($"Bereinige vorhandenes Ausgabeverzeichnis: {outputRoot}");
    CleanupOutputRoot(outputRoot);
}

Directory.CreateDirectory(outputRoot);
AppLog.Info("Ausgabeordner bereit.");
stepBar.SkipAction(" -- Ausgabeordner vorbereiten", "ok");

if (arguments.Debug)
{
    foreach (var logEntry in loadedDefinitions.LogEntries)
    {
        Console.WriteLine(logEntry);
    }
}

var generator = new Scaffolder(loadedDefinitions.Definitions, outputRoot, loadedDefinitions.ConnectionString, loadedDefinitions.Provider);
IReadOnlyList<string> generatedFiles;
try
{
    AppLog.Info("Starte Scaffold-Generierung.");
    stepBar.StartAction(" -- Tabellen API Dateien erzeugen");
    generatedFiles = generator.Generate();
    stepBar.CompleteAction();
}
catch (Exception exception)
{
    AppLog.Error("Fehler bei der Scaffold-Generierung.", exception);
    return 1;
}

stepBar.FlushLine();
Console.WriteLine($"Scaffold fuer {loadedDefinitions.Definitions.Count} DB-Objekt(e) erzeugt.");
Console.WriteLine($"Ausgabe: {outputRoot}");
if (arguments.Debug)
{
    foreach (var file in generatedFiles)
    {
        Console.WriteLine($"- {Path.GetRelativePath(outputRoot, file)}");
    }
}

if (arguments.AnalyzeAccessUi)
{
    stepBar.Section("3. Pages erstellen");
    stepBar.StartAction(" -- Forms analysieren und Pages erzeugen");
    var analyzeResult = await RunAccessUiAnalysisAsync(arguments);
    stepBar.CompleteAction(analyzeResult.Success ? "ok" : "fehler");
    if (!analyzeResult.Success)
    {
        return 1;
    }

    Console.WriteLine();
    Console.WriteLine($"  - Access-Analyse abgeschlossen: {analyzeResult.ObjectCount} Objekt(e).");
    Console.WriteLine($"    Ausgabe: {analyzeResult.OutputRoot}");
    foreach (var item in analyzeResult.OutputItems)
    {
        Console.WriteLine($"    - {item}");
    }

    stepBar.Section("4. Navigation erstellen");
    stepBar.SkipAction(" -- Menuestruktur aus Form-Links erzeugen", "ok");
}
else
{
    stepBar.Section("3. Pages erstellen");
    stepBar.SkipAction(" -- Pages werden durch Forms definiert", "ok");
    stepBar.Section("4. Navigation erstellen");
    stepBar.SkipAction(" -- Navigation aus Forms/Generated Menu", "ok");
}

return 0;

static void CleanupOutputRoot(string outputRoot)
{
    var directoriesToDelete = new[]
    {
        Path.Combine(outputRoot, "Bll"),
        Path.Combine(outputRoot, "Dal"),
        Path.Combine(outputRoot, "Web"),
        Path.Combine(outputRoot, "Components"),
        Path.Combine(outputRoot, "wwwroot"),
        Path.Combine(outputRoot, "App", "Bll"),
        Path.Combine(outputRoot, "App", "Dal"),
        Path.Combine(outputRoot, "App", "Web"),
        Path.Combine(outputRoot, "App", "Components"),
        Path.Combine(outputRoot, "App", "wwwroot")
    };

    var filesToDelete = new[]
    {
        Path.Combine(outputRoot, "Integration.md"),
        Path.Combine(outputRoot, "Itp.Trics.Tarif.Web.slnx"),
        Path.Combine(outputRoot, "Itp.App.Web.slnx"),
        Path.Combine(outputRoot, "Program.cs"),
        Path.Combine(outputRoot, "appsettings.json"),
        Path.Combine(outputRoot, "App", "Itp.App.Web.csproj"),
        Path.Combine(outputRoot, "App", "Program.cs"),
        Path.Combine(outputRoot, "App", "appsettings.json")
    };

    foreach (var directory in directoriesToDelete)
    {
        DeleteDirectoryIfExists(directory);
    }

    foreach (var file in filesToDelete)
    {
        DeleteFileIfExists(file);
    }
}

static void DeleteDirectoryIfExists(string path)
{
    if (!Directory.Exists(path))
    {
        return;
    }

    AppLog.Info($"Loesche Verzeichnis: {path}");
    ResetAttributesRecursive(path);
    Directory.Delete(path, recursive: true);
}

static void DeleteFileIfExists(string path)
{
    if (!File.Exists(path))
    {
        return;
    }

    AppLog.Info($"Loesche Datei: {path}");
    File.SetAttributes(path, FileAttributes.Normal);
    File.Delete(path);
}

static void ResetAttributesRecursive(string directory)
{
    foreach (var filePath in Directory.EnumerateFiles(directory, "*", SearchOption.AllDirectories))
    {
        File.SetAttributes(filePath, FileAttributes.Normal);
    }
}

static void PrintHelp()
{
    Console.WriteLine("""
---Access2WebMigrator---

Erzeugt repo-spezifische DAL/BLL/UI-Scaffolds direkt aus DB-Metadaten (Oracle oder SQL Server).

Aufruf:
  dotnet run --project Access2WebMigrator.csproj -- [--force] [--check-connection]
  dotnet run --project Access2WebMigrator.csproj -- --access-db-path=<path.accdb> [--force]
  dotnet run --project Access2WebMigrator.csproj -- --analyze-access-ui [--forms-filter=<pattern>] [--force]
  dotnet run --project Access2WebMigrator.csproj -- --generate-blazor-ui-stubs [--forms-filter=<pattern>] [--force]
  dotnet run --project Access2WebMigrator.csproj -- ... --debug

Beispiel:
  dotnet run --project Access2WebMigrator.csproj -- --force

Konfiguration:
  Die DB-Verbindung und die DB-Objekte werden aus dbcontext.json im aktuellen Verzeichnis gelesen.
  Mit --check-connection wird nur die DB-Verbindung geprueft (ohne Scaffold).
  Mit --access-db-path wird zuerst die Access-Datei (accdb/mdb) nach ./AccessExport geschrieben.
  Danach laeuft automatisch die Strukturerzeugung weiter (Scaffold bzw. Analyze/Stub je nach weiteren Flags).
  Mit --analyze-access-ui werden Access-Formulare/Reports analysiert und Artefakte unter publish/AccessUiAnalysis erzeugt.
  Mit --generate-blazor-ui-stubs werden zusaetzlich Razor-Stubs unter publish/App/Web/Components/Pages/Generated* erzeugt.
  Mit --debug werden detaillierte Log- und Dateiausgaben eingeblendet.
""");
}

static async Task<(bool Success, int ObjectCount, string OutputRoot, IReadOnlyList<string> OutputItems)> RunAccessUiAnalysisAsync(CommandArguments arguments)
{
    var exportRoot = Path.Combine(Environment.CurrentDirectory, "AccessExport");
    if (!Directory.Exists(exportRoot))
    {
        AppLog.Error($"AccessExport-Verzeichnis fehlt: {exportRoot}");
        return (false, 0, string.Empty, []);
    }

    var outputRoot = Path.GetFullPath(Path.Combine(Environment.CurrentDirectory, "publish"));
    if (Directory.Exists(outputRoot) && !arguments.Force)
    {
        AppLog.Error($"Ausgabeverzeichnis existiert bereits: {outputRoot}");
        AppLog.Error("Mit --force kann das Verzeichnis neu beschrieben werden.");
        return (false, 0, outputRoot, []);
    }

    if (Directory.Exists(outputRoot) && arguments.Force)
    {
        CleanupAccessUiArtifacts(outputRoot);
    }

    Directory.CreateDirectory(outputRoot);

    AppLog.Info($"Starte Access-Analyse. Filter: {arguments.FormsFilter ?? "<keiner>"}");
    var analysis = await AccessUiAnalyzer.AnalyzeAsync(exportRoot, arguments.FormsFilter);
    await AccessMigrationArtifactsWriter.WriteAsync(analysis, outputRoot, arguments.GenerateBlazorUiStubs);

    if (arguments.GenerateBlazorUiStubs)
    {
        try
        {
            var dbContext = await DbContextSettings.LoadAsync();
            var appRoot = Path.Combine(outputRoot, "App");
            Directory.CreateDirectory(appRoot);
            await File.WriteAllTextAsync(Path.Combine(appRoot, "appsettings.json"), Templates.RenderAppSettings(dbContext.ConnectionString));
        }
        catch (Exception exception)
        {
            AppLog.Error("Konnte appsettings.json fuer das generierte Projekt nicht schreiben.", exception);
            return (false, 0, outputRoot, []);
        }
    }

    var outputItems = new List<string>
    {
        $"AccessUiAnalysis{Path.DirectorySeparatorChar}migration-summary.json",
        $"AccessUiAnalysis{Path.DirectorySeparatorChar}generated-menu.json"
    };

    if (arguments.GenerateBlazorUiStubs)
    {
        outputItems.Add($"App{Path.DirectorySeparatorChar}Web{Path.DirectorySeparatorChar}Components{Path.DirectorySeparatorChar}Pages{Path.DirectorySeparatorChar}GeneratedForms");
        outputItems.Add($"App{Path.DirectorySeparatorChar}Web{Path.DirectorySeparatorChar}Components{Path.DirectorySeparatorChar}Pages{Path.DirectorySeparatorChar}GeneratedReports");
        outputItems.Add($"App{Path.DirectorySeparatorChar}Web{Path.DirectorySeparatorChar}Components{Path.DirectorySeparatorChar}Navigation{Path.DirectorySeparatorChar}GeneratedAccessSideMenu.razor");
        outputItems.Add($"App{Path.DirectorySeparatorChar}appsettings.json");
    }

    return (true, analysis.UiDefinitions.Count, outputRoot, outputItems);
}

static void CleanupAccessUiArtifacts(string outputRoot)
{
    DeleteDirectoryIfExists(Path.Combine(outputRoot, "AccessUiAnalysis"));
    DeleteDirectoryIfExists(Path.Combine(outputRoot, "App", "Web", "Components", "Pages", "GeneratedForms"));
    DeleteDirectoryIfExists(Path.Combine(outputRoot, "App", "Web", "Components", "Pages", "GeneratedReports"));
    DeleteDirectoryIfExists(Path.Combine(outputRoot, "App", "Web", "Components", "Navigation"));
}

internal static class DbObjectDefinitionFactory
{
    public static DefinitionBuildResult Create(DbObjectMetadata metadata)
    {
        var lookupBuildResult = CreateLookups(metadata);
        var lookups = lookupBuildResult.Lookups.ToList();
        var fields = CreateFields(metadata, lookups);
        if (fields.Count == 0)
        {
            throw new InvalidOperationException($"Im DB-Objekt {metadata.ObjectName} wurden keine Spalten erkannt.");
        }

        var baseSingularName = ToPascalCase(StripObjectPrefix(metadata.ObjectName));
        var singularName = metadata.ObjectType == DbObjectType.View ? baseSingularName + "View" : baseSingularName;
        var pluralName = metadata.ObjectType == DbObjectType.View ? PluralizeGerman(baseSingularName) + "View" : PluralizeGerman(baseSingularName);
        var viewName = string.Empty;
        var tableName = metadata.ObjectName;
        var usesGeneratedViewQuery = false;
        var viewClassName = string.Empty;
        var modelClassName = $"{singularName}Model";
        var reservedMemberNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            singularName,
            modelClassName
        };

        fields = EnsureNonConflictingFieldNames(fields, reservedMemberNames);
        var keyField = fields.FirstOrDefault(field => field.IsKey)
            ?? throw new InvalidOperationException($"Im DB-Objekt {metadata.ObjectName} wurde kein Primaerschluessel erkannt.");

        var definition = new ScaffoldDefinition
        {
            SourceObjectName = $"{metadata.Owner}.{metadata.ObjectName}",
            SourceObjectType = metadata.ObjectType,
            FeatureNameSingular = singularName,
            FeatureNamePlural = pluralName,
            Route = ToRoute(pluralName),
            TableName = tableName,
            EntityClassName = singularName,
            ViewName = viewName,
            ViewClassName = viewClassName,
            UsesGeneratedViewQuery = usesGeneratedViewQuery,
            KeyPropertyName = keyField.Name,
            ServiceInterfaceName = $"I{pluralName}Service",
            ServiceClassName = $"{pluralName}Service",
            ModelClassName = modelClassName,
            LookupOptionsClassName = $"{singularName}LookupOptionsModel",
            PageClassName = pluralName,
            EditDialogClassName = $"{pluralName}EditDialog",
            NavigationIcon = "Icons.Material.Filled.Extension",
            Fields = fields,
            Lookups = lookups
        };

        return new DefinitionBuildResult(definition, lookupBuildResult.LogEntries);
    }

    private static List<FieldDefinition> EnsureNonConflictingFieldNames(
        IReadOnlyList<FieldDefinition> fields,
        HashSet<string> reservedMemberNames)
    {
        var adjustedFields = new List<FieldDefinition>(fields.Count);
        var usedNames = new HashSet<string>(reservedMemberNames, StringComparer.OrdinalIgnoreCase);

        foreach (var field in fields)
        {
            var uniqueName = BuildUniqueMemberName(field.Name, usedNames);
            adjustedFields.Add(uniqueName.Equals(field.Name, StringComparison.Ordinal)
                ? field
                : field with { Name = uniqueName, Title = field.Title ?? BuildTitle(field.Name, field.IsKey) });
        }

        return adjustedFields;
    }

    private static string BuildUniqueMemberName(string baseName, HashSet<string> usedNames)
    {
        var candidate = string.IsNullOrWhiteSpace(baseName) ? "Wert" : baseName;
        if (!usedNames.Contains(candidate))
        {
            usedNames.Add(candidate);
            return candidate;
        }

        var suffix = 2;
        while (usedNames.Contains(candidate + suffix.ToString(CultureInfo.InvariantCulture)))
        {
            suffix++;
        }

        var uniqueName = candidate + suffix.ToString(CultureInfo.InvariantCulture);
        usedNames.Add(uniqueName);
        return uniqueName;
    }

    private static List<FieldDefinition> CreateFields(DbObjectMetadata metadata, IReadOnlyList<LookupDefinition> lookups)
    {
        var fields = new List<FieldDefinition>();
        var lookupsByColumn = lookups.ToDictionary(lookup => lookup.ForeignKeyColumnName, StringComparer.OrdinalIgnoreCase);
        var fieldIndexesByPropertyName = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);

        foreach (var column in metadata.Columns.OrderBy(column => column.Position))
        {
            var propertyName = ToPropertyName(column.ColumnName);
            var readOnly = IsReadOnlyField(propertyName);
            var typeMetadata = CreateTypeMetadata(column, metadata.Provider);
            var supported = typeMetadata.SupportedInModel;
            var isKey = metadata.PrimaryKeyColumns.Contains(column.ColumnName);
            var isDate = typeMetadata.ClrType.StartsWith("DateTime", StringComparison.Ordinal);
            var lookup = lookupsByColumn.GetValueOrDefault(column.ColumnName);
            var isLookup = lookup is not null;
            var list = supported && !isKey && !readOnly;
            var edit = supported && !isKey && !readOnly;
            var candidateField = new FieldDefinition
            {
                Name = propertyName,
                ClrType = typeMetadata.ClrType,
                ColumnName = column.ColumnName,
                Title = BuildTitle(propertyName, isKey),
                InEntity = true,
                InView = true,
                InModel = supported,
                List = list,
                Edit = edit,
                Load = supported,
                Save = supported && !readOnly,
                Required = typeMetadata.Required,
                MaxLength = typeMetadata.MaxLength,
                Precision = typeMetadata.Precision,
                ColumnType = typeMetadata.ColumnType,
                Format = isDate ? "dd.MM.yyyy" : null,
                LookupName = lookup?.Name,
                FilterMode = isLookup ? FilterMode.Lookup : list ? FilterMode.Text : FilterMode.None,
                FilterPropertyName = isLookup ? propertyName : null,
                ToolbarFilter = isLookup,
                Editor = isLookup ? EditorKind.Lookup : isDate ? EditorKind.Date : EditorKind.Text,
                ReadOnly = readOnly,
                IsKey = isKey
            };

            if (fieldIndexesByPropertyName.TryGetValue(propertyName, out var existingIndex))
            {
                var existingField = fields[existingIndex];
                var selectedField = SelectPreferredField(existingField, candidateField);
                fields[existingIndex] = selectedField;
                AppLog.Info($"Doppelte Property zusammengefuehrt fuer {metadata.ObjectName}: {propertyName} ({existingField.ColumnName}, {candidateField.ColumnName}) -> {selectedField.ColumnName}");
                continue;
            }

            fieldIndexesByPropertyName[propertyName] = fields.Count;
            fields.Add(candidateField);
        }

        if (fields.All(field => !field.IsKey))
        {
            var fallbackKey = fields.FirstOrDefault(field => field.Name.EndsWith("Id", StringComparison.Ordinal));
            if (fallbackKey is not null)
            {
                fields[fields.IndexOf(fallbackKey)] = fallbackKey with
                {
                    IsKey = true,
                    Title = BuildTitle(fallbackKey.Name, isKey: true),
                    List = false,
                    Edit = false,
                    FilterMode = FilterMode.None
                };
            }
        }

        return fields;
    }

    private static FieldDefinition SelectPreferredField(FieldDefinition existingField, FieldDefinition candidateField)
    {
        if (candidateField.IsKey && !existingField.IsKey)
        {
            return candidateField;
        }

        if (existingField.IsKey && !candidateField.IsKey)
        {
            return existingField;
        }

        if (existingField.IsNullableValueType && candidateField.IsValueType && existingField.ClrType.TrimEnd('?').Equals(candidateField.ClrType, StringComparison.Ordinal))
        {
            return candidateField;
        }

        if (candidateField.IsNullableValueType && existingField.IsValueType && candidateField.ClrType.TrimEnd('?').Equals(existingField.ClrType, StringComparison.Ordinal))
        {
            return existingField;
        }

        if (candidateField.Required && !existingField.Required)
        {
            return candidateField;
        }

        if (existingField.Required && !candidateField.Required)
        {
            return existingField;
        }

        return existingField;
    }

    private static LookupBuildResult CreateLookups(DbObjectMetadata metadata)
    {
        var lookups = new List<LookupDefinition>();
        var logEntries = new List<string>
        {
            $"[FK] Quelle: {metadata.Owner}.{metadata.ObjectName} ({metadata.ObjectType})",
            $"[FK] Erkannte Foreign Keys: {metadata.ForeignKeys.Count}"
        };

        if (metadata.ForeignKeys.Count == 0)
        {
            logEntries.Add("[FK] Keine Foreign Keys in den Oracle-Metadaten gefunden.");
            return new LookupBuildResult(lookups, logEntries);
        }

        foreach (var foreignKey in metadata.ForeignKeys.OrderBy(foreignKey => foreignKey.ColumnPosition))
        {
            var sourceInfo = foreignKey.SourceObjectName.Equals(foreignKey.ConstraintObjectName, StringComparison.OrdinalIgnoreCase)
                ? foreignKey.SourceObjectName
                : $"{foreignKey.SourceObjectName} via {foreignKey.ConstraintObjectName}";
            var prefix = $"[FK] {sourceInfo}: {foreignKey.ColumnName} -> {foreignKey.ReferencedOwner}.{foreignKey.ReferencedObjectName}.{foreignKey.ReferencedColumnName}";
            var localColumn = metadata.Columns.FirstOrDefault(column => column.ColumnName.Equals(foreignKey.ColumnName, StringComparison.OrdinalIgnoreCase));
            if (localColumn is null)
            {
                logEntries.Add($"{prefix}: verworfen, lokale Spalte wurde nicht gefunden.");
                continue;
            }

            var localType = CreateTypeMetadata(localColumn, metadata.Provider);
            if (localType.ClrType is not "int" and not "int?")
            {
                logEntries.Add($"{prefix}: verworfen, lokaler Typ {localType.ClrType} ist nicht als Lookup unterstuetzt.");
                continue;
            }

            var textColumn = FindLookupTextColumn(foreignKey.ReferencedObjectName, foreignKey.ReferencedColumns);
            if (textColumn is null)
            {
                var textCandidates = FindLookupTextCandidates(foreignKey.ReferencedObjectName, foreignKey.ReferencedColumns)
                    .Select(column => column.ColumnName)
                    .ToList();
                var candidateText = textCandidates.Count == 0 ? "keine" : string.Join(", ", textCandidates);
                logEntries.Add($"{prefix}: verworfen, keine eindeutige Textspalte gefunden (Kandidaten: {candidateText}).");
                continue;
            }

            var targetIdColumn = foreignKey.ReferencedColumns.FirstOrDefault(column => column.ColumnName.Equals(foreignKey.ReferencedColumnName, StringComparison.OrdinalIgnoreCase))
                ?? foreignKey.ReferencedColumns.FirstOrDefault(column => column.ColumnName.EndsWith("ID", StringComparison.OrdinalIgnoreCase));
            if (targetIdColumn is null)
            {
                logEntries.Add($"{prefix}: verworfen, Ziel-ID-Spalte konnte nicht bestimmt werden.");
                continue;
            }

            var lookup = new LookupDefinition
            {
                Name = $"{ToPropertyName(foreignKey.ColumnName)}Lookup",
                ForeignKeyColumnName = foreignKey.ColumnName,
                EntityClassName = ToPascalCase(StripObjectPrefix(foreignKey.ReferencedObjectName)),
                TableName = foreignKey.ReferencedObjectName,
                IdPropertyName = "Id",
                ReferencedColumnName = targetIdColumn.ColumnName,
                TextPropertyName = "Text",
                TextColumnName = textColumn.ColumnName,
                DisplayPropertyName = $"{ToPropertyName(foreignKey.ColumnName)}Text",
                OrderBy = ["Text"]
            };

            lookups.Add(lookup);
            logEntries.Add($"{prefix}: Lookup aktiviert mit Textspalte {textColumn.ColumnName}.");
        }

        logEntries.Add($"[FK] Eingebaute Lookups: {lookups.Count}");
        return new LookupBuildResult(lookups, logEntries);
    }

    private static DbColumnMetadata? FindLookupTextColumn(string referencedObjectName, IReadOnlyList<DbColumnMetadata> columns)
    {
        var candidates = FindLookupTextCandidates(referencedObjectName, columns)
            .Select(column => new { Column = column, Score = GetLookupTextCandidateScore(referencedObjectName, column) })
            .Where(entry => entry.Score > 0)
            .OrderByDescending(entry => entry.Score)
            .ThenBy(entry => entry.Column.Position)
            .ToList();

        if (candidates.Count == 0)
        {
            return null;
        }

        if (candidates.Count == 1)
        {
            return candidates[0].Column;
        }

        return candidates[0].Score > candidates[1].Score
            ? candidates[0].Column
            : null;
    }

    private static IReadOnlyList<DbColumnMetadata> FindLookupTextCandidates(string referencedObjectName, IReadOnlyList<DbColumnMetadata> columns)
    {
        return columns
            .Where(column => GetLookupTextCandidateScore(referencedObjectName, column) > 0)
            .OrderByDescending(column => GetLookupTextCandidateScore(referencedObjectName, column))
            .ThenBy(column => column.Position)
            .ToList();
    }

    private static int GetLookupTextCandidateScore(string referencedObjectName, DbColumnMetadata column)
    {
        if (!IsTextualBusinessColumn(column))
        {
            return 0;
        }

        var columnName = DbIdentifier.Normalize(column.ColumnName);
        var normalizedColumnName = NormalizeIdentifierToken(columnName);
        var objectStem = NormalizeIdentifierToken(StripObjectPrefix(referencedObjectName));

        if (!string.IsNullOrWhiteSpace(objectStem))
        {
            if (normalizedColumnName.Equals(objectStem + "BEZEICHNUNG", StringComparison.Ordinal)
                || normalizedColumnName.Equals(objectStem + "NAME", StringComparison.Ordinal)
                || normalizedColumnName.Equals(objectStem + "TEXT", StringComparison.Ordinal)
                || normalizedColumnName.Equals(objectStem + "TITEL", StringComparison.Ordinal)
                || normalizedColumnName.Equals(objectStem + "BEZ", StringComparison.Ordinal))
            {
                return 100;
            }

            if (normalizedColumnName.Equals(objectStem, StringComparison.Ordinal))
            {
                return 95;
            }

            if (normalizedColumnName.Equals(objectStem + "KBEZ", StringComparison.Ordinal))
            {
                return 90;
            }
        }

        if (columnName.Contains("BEZEICHNUNG", StringComparison.Ordinal))
        {
            return 80;
        }

        if (columnName.EndsWith("BEZ", StringComparison.Ordinal))
        {
            return 70;
        }

        if (columnName.EndsWith("KBEZ", StringComparison.Ordinal))
        {
            return 60;
        }

        if (columnName.Contains("NAME", StringComparison.Ordinal)
            || columnName.Contains("TEXT", StringComparison.Ordinal)
            || columnName.Contains("TITEL", StringComparison.Ordinal)
            || columnName.Contains("ANZEIGE", StringComparison.Ordinal)
            || columnName.Contains("BESCHREIB", StringComparison.Ordinal))
        {
            return 50;
        }

        if (!string.IsNullOrWhiteSpace(objectStem)
            && (normalizedColumnName.StartsWith(objectStem, StringComparison.Ordinal)
                || normalizedColumnName.Contains(objectStem, StringComparison.Ordinal)
                || objectStem.StartsWith(normalizedColumnName, StringComparison.Ordinal)))
        {
            return 40;
        }

        return 10;
    }

    private static bool IsTextualBusinessColumn(DbColumnMetadata column)
    {
        if (!IsTextualType(column.DataType))
        {
            return false;
        }

        var columnName = DbIdentifier.Normalize(column.ColumnName);
        if (columnName.Contains("ID", StringComparison.Ordinal)
            || columnName.Contains("CODE", StringComparison.Ordinal)
            || columnName.Contains("SCHLUESSEL", StringComparison.Ordinal)
            || columnName.Contains("KEY", StringComparison.Ordinal)
            || columnName.Contains("MANDANT", StringComparison.Ordinal)
            || columnName.Contains("GUELTIG", StringComparison.Ordinal)
            || columnName.Contains("LETZTEAENDERUNG", StringComparison.Ordinal)
            || columnName.Contains("BENUTZER", StringComparison.Ordinal)
            || columnName.Contains("ERSTELLT", StringComparison.Ordinal)
            || columnName.Contains("GEAENDERT", StringComparison.Ordinal)
            || columnName.Contains("SPERR", StringComparison.Ordinal)
            || columnName.StartsWith("KZ", StringComparison.Ordinal))
        {
            return false;
        }

        return true;
    }

    private static string NormalizeIdentifierToken(string value)
        => Regex.Replace(DbIdentifier.Normalize(value), "[^A-Z0-9]", string.Empty, RegexOptions.CultureInvariant);

    private static bool IsTextualType(string dataType)
    {
        var normalizedType = dataType.ToUpperInvariant();
        return normalizedType.StartsWith("VARCHAR", StringComparison.Ordinal)
            || normalizedType is "CHAR" or "NCHAR" or "NVARCHAR2" or "NVARCHAR" or "TEXT" or "NTEXT" or "CLOB" or "NCLOB" or "LONG" or "XML";
    }

    private static TypeMetadata CreateTypeMetadata(DbColumnMetadata column, DataProvider provider)
    {
        if (provider == DataProvider.SqlServer)
        {
            return CreateSqlServerTypeMetadata(column);
        }

        var required = column.Required;
        var baseType = column.DataType.ToUpperInvariant();

        if (baseType.StartsWith("VARCHAR", StringComparison.Ordinal) || baseType is "CHAR" or "NCHAR" or "NVARCHAR2" or "CLOB" or "NCLOB" or "LONG")
        {
            return new TypeMetadata(required ? "string" : "string?", required, column.Length, null, null, SupportedInModel: true);
        }

        if (baseType is "DATE" || baseType.StartsWith("TIMESTAMP", StringComparison.Ordinal))
        {
            return new TypeMetadata("DateTime?", required, null, null, baseType, SupportedInModel: true);
        }

        if (baseType is "NUMBER" or "DECIMAL" or "NUMERIC")
        {
            var precision = column.Precision;
            var scale = column.Scale ?? 0;
            if (scale == 0 && precision is <= 4)
            {
                return new TypeMetadata(required ? "int" : "int?", required, null, precision, null, SupportedInModel: true);
            }

            if (scale == 0)
            {
                return new TypeMetadata(required ? "int" : "int?", required, null, precision, null, SupportedInModel: true);
            }

            return new TypeMetadata(required ? "decimal" : "decimal?", required, null, precision, null, SupportedInModel: true);
        }

        if (baseType is "FLOAT" or "BINARY_FLOAT" or "BINARY_DOUBLE")
        {
            return new TypeMetadata(required ? "double" : "double?", required, null, column.Precision, null, SupportedInModel: true);
        }

        if (baseType is "BLOB" or "RAW" or "LONG RAW")
        {
            return new TypeMetadata("string?", required, null, null, baseType, SupportedInModel: false);
        }

        return new TypeMetadata("string?", required, column.Length, null, baseType, SupportedInModel: true);
    }

    private static TypeMetadata CreateSqlServerTypeMetadata(DbColumnMetadata column)
    {
        var required = column.Required;
        var baseType = column.DataType.ToUpperInvariant();
        if (baseType is "VARCHAR" or "NVARCHAR" or "CHAR" or "NCHAR" or "TEXT" or "NTEXT" or "XML")
        {
            return new TypeMetadata(required ? "string" : "string?", required, column.Length, null, null, SupportedInModel: true);
        }

        if (baseType is "DATE" or "DATETIME" or "DATETIME2" or "SMALLDATETIME" or "DATETIMEOFFSET")
        {
            return new TypeMetadata(required ? "DateTime" : "DateTime?", required, null, null, baseType, SupportedInModel: true);
        }

        if (baseType is "TIME")
        {
            return new TypeMetadata(required ? "TimeSpan" : "TimeSpan?", required, null, null, baseType, SupportedInModel: true);
        }

        if (baseType is "UNIQUEIDENTIFIER")
        {
            return new TypeMetadata(required ? "Guid" : "Guid?", required, null, null, baseType, SupportedInModel: true);
        }

        if (baseType is "BIT")
        {
            return new TypeMetadata(required ? "bool" : "bool?", required, null, null, baseType, SupportedInModel: true);
        }

        if (baseType is "TINYINT")
        {
            return new TypeMetadata(required ? "byte" : "byte?", required, null, null, baseType, SupportedInModel: true);
        }

        if (baseType is "SMALLINT")
        {
            return new TypeMetadata(required ? "short" : "short?", required, null, null, baseType, SupportedInModel: true);
        }

        if (baseType is "INT")
        {
            return new TypeMetadata(required ? "int" : "int?", required, null, null, baseType, SupportedInModel: true);
        }

        if (baseType is "BIGINT")
        {
            return new TypeMetadata(required ? "long" : "long?", required, null, null, baseType, SupportedInModel: true);
        }

        if (baseType is "DECIMAL" or "NUMERIC" or "MONEY" or "SMALLMONEY")
        {
            return new TypeMetadata(required ? "decimal" : "decimal?", required, null, column.Precision, baseType, SupportedInModel: true);
        }

        if (baseType is "REAL")
        {
            return new TypeMetadata(required ? "float" : "float?", required, null, null, baseType, SupportedInModel: true);
        }

        if (baseType is "FLOAT")
        {
            return new TypeMetadata(required ? "double" : "double?", required, null, null, baseType, SupportedInModel: true);
        }

        if (baseType is "BINARY" or "VARBINARY" or "IMAGE" or "ROWVERSION" or "TIMESTAMP")
        {
            return new TypeMetadata(required ? "byte[]" : "byte[]?", required, null, null, baseType, SupportedInModel: false);
        }

        return new TypeMetadata("string?", required, column.Length, null, baseType, SupportedInModel: true);
    }

    private static string StripObjectPrefix(string objectName)
    {
        var name = StripViewPrefix(objectName);
        var separatorIndex = name.IndexOf('_');
        if (separatorIndex is > 0 and <= 3)
        {
            return name[(separatorIndex + 1)..];
        }

        return name;
    }

    private static string StripViewPrefix(string objectName)
        => objectName.StartsWith("V_", StringComparison.OrdinalIgnoreCase) ? objectName[2..] : objectName;

    private static string ToPropertyName(string columnName)
    {
        var normalizedName = Regex.Replace(columnName, @"(?<!_)ID$", "_ID", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
        normalizedName = NormalizeForIdentifier(normalizedName);

        var tokens = Regex.Split(normalizedName, @"[^A-Za-z0-9]+", RegexOptions.CultureInvariant)
            .Where(token => !string.IsNullOrWhiteSpace(token))
            .ToList();

        var name = string.Concat(tokens.Select(ToPascalToken));
        if (string.IsNullOrWhiteSpace(name))
        {
            return "Field";
        }

        if (!char.IsLetter(name[0]) && name[0] != '_')
        {
            return "Field" + name;
        }

        return name;
    }

    private static string ToPascalCase(string value)
        => string.Concat(value
            .Split(['_', '-', ' '], StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries)
            .Select(ToPascalToken));

    private static string ToPascalToken(string token)
    {
        if (token.Equals("ID", StringComparison.OrdinalIgnoreCase))
        {
            return "Id";
        }

        var lower = token.ToLowerInvariant();
        return char.ToUpperInvariant(lower[0]) + lower[1..];
    }

    private static string NormalizeForIdentifier(string value)
    {
        var replacements = new Dictionary<string, string>(StringComparer.Ordinal)
        {
            ["Ä"] = "Ae",
            ["Ö"] = "Oe",
            ["Ü"] = "Ue",
            ["ä"] = "ae",
            ["ö"] = "oe",
            ["ü"] = "ue",
            ["ß"] = "ss"
        };

        var replaced = value;
        foreach (var pair in replacements)
        {
            replaced = replaced.Replace(pair.Key, pair.Value, StringComparison.Ordinal);
        }

        var decomposed = replaced.Normalize(NormalizationForm.FormD);
        var builder = new StringBuilder(decomposed.Length);
        foreach (var ch in decomposed)
        {
            var category = CharUnicodeInfo.GetUnicodeCategory(ch);
            if (category != UnicodeCategory.NonSpacingMark)
            {
                builder.Append(ch);
            }
        }

        return builder.ToString().Normalize(NormalizationForm.FormC);
    }

    private static string PluralizeGerman(string singular)
    {
        if (singular.EndsWith("e", StringComparison.Ordinal))
        {
            return singular + "n";
        }

        if (singular.EndsWith("is", StringComparison.Ordinal))
        {
            return singular + "e";
        }

        if (singular.EndsWith("er", StringComparison.Ordinal) || singular.EndsWith("el", StringComparison.Ordinal))
        {
            return singular;
        }

        return singular + "e";
    }

    private static string ToRoute(string pluralName) => pluralName.ToLowerInvariant();

    private static string SanitizeRouteSegment(string value)
        => value.Trim().Trim('"').Replace("\"", string.Empty, StringComparison.Ordinal).Replace('.', '-').Replace('_', '-').ToLowerInvariant();

    private static string? BuildTitle(string propertyName, bool isKey)
    {
        if (isKey)
        {
            return null;
        }

        var title = SplitCamelCase(propertyName);
        return title.Replace(" Id", string.Empty, StringComparison.Ordinal);
    }

    private static bool IsReadOnlyField(string propertyName)
        => propertyName.Contains("LetzteAenderung", StringComparison.OrdinalIgnoreCase)
            || propertyName.Contains("Erstellt", StringComparison.OrdinalIgnoreCase)
            || propertyName.Contains("Geaendert", StringComparison.OrdinalIgnoreCase);

    private static string SplitCamelCase(string value)
    {
        var builder = new StringBuilder(value.Length + 8);
        for (var index = 0; index < value.Length; index++)
        {
            var current = value[index];
            if (index > 0
                && char.IsUpper(current)
                && (!char.IsUpper(value[index - 1]) || index + 1 < value.Length && char.IsLower(value[index + 1])))
            {
                builder.Append(' ');
            }

            builder.Append(current);
        }

        return builder.ToString();
    }

    private sealed record TypeMetadata(string ClrType, bool Required, int? MaxLength, int? Precision, string? ColumnType, bool SupportedInModel);
}

internal sealed record DefinitionBuildResult(ScaffoldDefinition Definition, IReadOnlyList<string> LogEntries);
internal sealed record LookupBuildResult(IReadOnlyList<LookupDefinition> Lookups, IReadOnlyList<string> LogEntries);

internal sealed record DbContextSettings(string ConnectionString, string? Schema, IReadOnlyList<string> DbObjectNames, DataProvider Provider)
{
    public static async Task<DbContextSettings> LoadAsync()
    {
        var path = ResolvePath();
        AppLog.Info($"Lese dbcontext.json: {path}");
        if (!File.Exists(path))
        {
            throw new InvalidOperationException($"dbcontext.json nicht gefunden: {path}");
        }

        var json = await File.ReadAllTextAsync(path);
        var settings = JsonSerializer.Deserialize<DbContextSettingsFile>(json, JsonOptions.Default)
            ?? throw new InvalidOperationException("dbcontext.json konnte nicht gelesen werden.");

        if (string.IsNullOrWhiteSpace(settings.ConnectionString))
        {
            throw new InvalidOperationException("In dbcontext.json fehlt connectionString.");
        }

        var dbObjectNames = settings.DbObjectNames
            .Where(name => !string.IsNullOrWhiteSpace(name))
            .Select(name => name.Trim())
            .ToList();

        var duplicateDbObjectNames = dbObjectNames
            .GroupBy(DbIdentifier.Normalize, StringComparer.OrdinalIgnoreCase)
            .Where(group => group.Count() > 1)
            .Select(group => group.Key)
            .OrderBy(value => value, StringComparer.OrdinalIgnoreCase)
            .ToList();

        if (duplicateDbObjectNames.Count > 0)
        {
            AppLog.Info($"Doppelte DB-Objekte in dbcontext.json werden uebersprungen: {string.Join(", ", duplicateDbObjectNames)}");
        }

        dbObjectNames = dbObjectNames
            .Distinct(StringComparer.OrdinalIgnoreCase)
            .ToList();

        var provider = ResolveProvider(settings.Provider, settings.ConnectionString);
        var schema = string.IsNullOrWhiteSpace(settings.Schema)
            ? (provider == DataProvider.SqlServer ? "dbo" : settings.Schema)
            : settings.Schema;

        var normalizedSchema = DbIdentifier.NormalizeForProvider(schema, provider);
        AppLog.Info($"dbcontext.json geladen. Provider={provider}, Schema={normalizedSchema}, DB-Objekte={dbObjectNames.Count}");
        return new DbContextSettings(settings.ConnectionString, normalizedSchema, dbObjectNames, provider);
    }

    private static DataProvider ResolveProvider(string? configuredProvider, string connectionString)
    {
        if (!string.IsNullOrWhiteSpace(configuredProvider))
        {
            if (string.Equals(configuredProvider, "oracle", StringComparison.OrdinalIgnoreCase))
            {
                return DataProvider.Oracle;
            }

            if (string.Equals(configuredProvider, "sqlserver", StringComparison.OrdinalIgnoreCase) || string.Equals(configuredProvider, "sql", StringComparison.OrdinalIgnoreCase))
            {
                return DataProvider.SqlServer;
            }

            throw new InvalidOperationException($"Unbekannter provider in dbcontext.json: {configuredProvider}");
        }

        var normalized = connectionString.ToUpperInvariant();
        if (normalized.Contains("(DESCRIPTION=", StringComparison.Ordinal) || normalized.Contains("USER ID=", StringComparison.Ordinal) && normalized.Contains("DATA SOURCE=", StringComparison.Ordinal))
        {
            return DataProvider.Oracle;
        }

        if (normalized.Contains("SERVER=", StringComparison.Ordinal)
            || normalized.Contains("DATA SOURCE=", StringComparison.Ordinal)
            || normalized.Contains("INITIAL CATALOG=", StringComparison.Ordinal)
            || normalized.Contains("TRUSTED_CONNECTION=", StringComparison.Ordinal))
        {
            return DataProvider.SqlServer;
        }

        throw new InvalidOperationException("Provider konnte nicht aus dbcontext.json bestimmt werden. Bitte 'provider' auf 'Oracle' oder 'SqlServer' setzen.");
    }

    private static string ResolvePath()
    {
        var currentDirectoryPath = Path.Combine(Environment.CurrentDirectory, "dbcontext.json");
        if (File.Exists(currentDirectoryPath))
        {
            return currentDirectoryPath;
        }

        return Path.Combine(AppContext.BaseDirectory, "dbcontext.json");
    }
}

internal static class DbObjectMetadataReader
{
    public static async Task<DbObjectMetadata> ReadAsync(string dbObjectName, DbContextSettings settings)
    {
        return settings.Provider switch
        {
            DataProvider.Oracle => await ReadOracleAsync(dbObjectName, settings),
            DataProvider.SqlServer => await ReadSqlServerAsync(dbObjectName, settings),
            _ => throw new InvalidOperationException($"Nicht unterstuetzter Provider: {settings.Provider}")
        };
    }

    private static async Task<DbObjectMetadata> ReadOracleAsync(string dbObjectName, DbContextSettings settings)
    {
        var reference = DbObjectReference.Parse(dbObjectName, settings.Schema, settings.Provider);
        AppLog.Info($"Lese Metadaten (Oracle) fuer {reference.DisplayName}.");
        await using var connection = new OracleConnection(settings.ConnectionString);
        await connection.OpenAsync();

        var objectType = await ReadObjectTypeOracleAsync(connection, reference);
        var columns = await ReadColumnsOracleAsync(connection, reference);
        if (columns.Count == 0)
        {
            throw new InvalidOperationException($"Das DB-Objekt {reference.DisplayName} wurde gefunden, aber es wurden keine Spalten gelesen.");
        }

        var primaryKeyColumns = objectType == DbObjectType.Table
            ? await ReadPrimaryKeyColumnsOracleAsync(connection, reference)
            : [];
        if (primaryKeyColumns.Count == 0)
        {
            InferPrimaryKey(columns, primaryKeyColumns);
        }

        var foreignKeys = await ReadForeignKeysForObjectOracleAsync(connection, reference, objectType);
        return new DbObjectMetadata(reference.Owner, reference.ObjectName, objectType, columns, primaryKeyColumns, foreignKeys, DataProvider.Oracle);
    }

    private static async Task<DbObjectMetadata> ReadSqlServerAsync(string dbObjectName, DbContextSettings settings)
    {
        var requestedReference = DbObjectReference.Parse(dbObjectName, settings.Schema, settings.Provider);
        AppLog.Info($"Lese Metadaten (SqlServer) fuer {requestedReference.DisplayName}.");
        await using var connection = new SqlConnection(settings.ConnectionString);
        try
        {
            await connection.OpenAsync();
        }
        catch (SqlException exception)
        {
            var builder = new SqlConnectionStringBuilder(settings.ConnectionString);
            var dataSource = builder.DataSource;
            throw new InvalidOperationException(
                $"SQL-Server-Verbindung fehlgeschlagen (DataSource='{dataSource}', InitialCatalog='{builder.InitialCatalog}'). " +
                "Bitte Server/Instanz/Port, Firewall und Authentifizierung pruefen.", exception);
        }

        var reference = await ResolveSqlServerReferenceAsync(connection, requestedReference);
        var objectType = await ReadObjectTypeSqlServerAsync(connection, reference);
        var columns = await ReadColumnsSqlServerAsync(connection, reference);
        if (columns.Count == 0)
        {
            throw new InvalidOperationException($"Das DB-Objekt {reference.DisplayName} wurde gefunden, aber es wurden keine Spalten gelesen.");
        }

        var primaryKeyColumns = objectType == DbObjectType.Table
            ? await ReadPrimaryKeyColumnsSqlServerAsync(connection, reference)
            : [];
        if (primaryKeyColumns.Count == 0)
        {
            InferPrimaryKey(columns, primaryKeyColumns);
        }

        var foreignKeys = await ReadForeignKeysForObjectSqlServerAsync(connection, reference, objectType);
        return new DbObjectMetadata(reference.Owner, reference.ObjectName, objectType, columns, primaryKeyColumns, foreignKeys, DataProvider.SqlServer);
    }

    private static async Task<DbObjectReference> ResolveSqlServerReferenceAsync(SqlConnection connection, DbObjectReference reference)
    {
        const string sqlCatalog = """
SELECT TOP (1) s.name, o.name
FROM sys.objects o
JOIN sys.schemas s ON s.schema_id = o.schema_id
WHERE o.type IN ('U', 'V')
  AND s.name COLLATE Latin1_General_100_CI_AI = @schemaName COLLATE Latin1_General_100_CI_AI
  AND o.name COLLATE Latin1_General_100_CI_AI = @objectName COLLATE Latin1_General_100_CI_AI
""";

        await using var command = new SqlCommand(sqlCatalog, connection);
        command.Parameters.AddWithValue("@schemaName", reference.Owner);
        command.Parameters.AddWithValue("@objectName", reference.ObjectName);

        await using (var reader = await command.ExecuteReaderAsync())
        {
            if (await reader.ReadAsync())
            {
                var resolved = new DbObjectReference(reader.GetString(0), reader.GetString(1));
                if (!resolved.DisplayName.Equals(reference.DisplayName, StringComparison.Ordinal))
                {
                    AppLog.Info($"SQL-Objekt aufgeloest: {reference.DisplayName} -> {resolved.DisplayName}");
                }

                return resolved;
            }
        }

        const string sqlInformationSchema = """
SELECT TOP (1) TABLE_SCHEMA, TABLE_NAME
FROM INFORMATION_SCHEMA.TABLES
WHERE TABLE_SCHEMA COLLATE Latin1_General_100_CI_AI = @schemaName COLLATE Latin1_General_100_CI_AI
  AND TABLE_NAME COLLATE Latin1_General_100_CI_AI = @objectName COLLATE Latin1_General_100_CI_AI
  AND TABLE_TYPE IN ('BASE TABLE', 'VIEW')
""";

        await using var infoCommand = new SqlCommand(sqlInformationSchema, connection);
        infoCommand.Parameters.AddWithValue("@schemaName", reference.Owner);
        infoCommand.Parameters.AddWithValue("@objectName", reference.ObjectName);
        await using (var infoReader = await infoCommand.ExecuteReaderAsync())
        {
            if (await infoReader.ReadAsync())
            {
                var resolved = new DbObjectReference(infoReader.GetString(0), infoReader.GetString(1));
                if (!resolved.DisplayName.Equals(reference.DisplayName, StringComparison.Ordinal))
                {
                    AppLog.Info($"SQL-Objekt ueber INFORMATION_SCHEMA aufgeloest: {reference.DisplayName} -> {resolved.DisplayName}");
                }

                return resolved;
            }
        }

        var nonTableOrViewType = await TryReadSqlServerNonTableOrViewTypeAsync(connection, reference);
        if (!string.IsNullOrWhiteSpace(nonTableOrViewType))
        {
            throw new InvalidOperationException($"DB-Objekt ist kein TABLE/VIEW: {reference.DisplayName} (Typ: {nonTableOrViewType})");
        }

        throw new InvalidOperationException($"DB-Objekt nicht gefunden: {reference.DisplayName}");
    }

    private static async Task<string?> TryReadSqlServerNonTableOrViewTypeAsync(SqlConnection connection, DbObjectReference reference)
    {
        const string sqlSysObjects = """
SELECT TOP (1) o.type_desc
FROM sys.objects o
JOIN sys.schemas s ON s.schema_id = o.schema_id
WHERE s.name COLLATE Latin1_General_100_CI_AI = @schemaName COLLATE Latin1_General_100_CI_AI
  AND o.name COLLATE Latin1_General_100_CI_AI = @objectName COLLATE Latin1_General_100_CI_AI
  AND o.type NOT IN ('U', 'V')
""";

        await using var sysObjectsCommand = new SqlCommand(sqlSysObjects, connection);
        sysObjectsCommand.Parameters.AddWithValue("@schemaName", reference.Owner);
        sysObjectsCommand.Parameters.AddWithValue("@objectName", reference.ObjectName);
        var sysObjectType = await sysObjectsCommand.ExecuteScalarAsync();
        if (sysObjectType is not null)
        {
            return sysObjectType.ToString();
        }

        const string sqlRoutines = """
SELECT TOP (1) ROUTINE_TYPE
FROM INFORMATION_SCHEMA.ROUTINES
WHERE ROUTINE_SCHEMA COLLATE Latin1_General_100_CI_AI = @schemaName COLLATE Latin1_General_100_CI_AI
  AND ROUTINE_NAME COLLATE Latin1_General_100_CI_AI = @objectName COLLATE Latin1_General_100_CI_AI
""";

        await using var routinesCommand = new SqlCommand(sqlRoutines, connection);
        routinesCommand.Parameters.AddWithValue("@schemaName", reference.Owner);
        routinesCommand.Parameters.AddWithValue("@objectName", reference.ObjectName);
        var routineType = await routinesCommand.ExecuteScalarAsync();
        return routineType?.ToString();
    }

    private static async Task<DbObjectType> ReadObjectTypeOracleAsync(OracleConnection connection, DbObjectReference reference)
    {
        const string sql = """
SELECT OBJECT_TYPE
FROM ALL_OBJECTS
WHERE OWNER = :owner
  AND OBJECT_NAME = :objectName
  AND OBJECT_TYPE IN ('TABLE', 'VIEW')
FETCH FIRST 1 ROWS ONLY
""";

        await using var command = CreateOracleCommand(connection, sql);
        command.Parameters.Add("owner", OracleDbType.Varchar2, reference.Owner, ParameterDirection.Input);
        command.Parameters.Add("objectName", OracleDbType.Varchar2, reference.ObjectName, ParameterDirection.Input);

        var value = await command.ExecuteScalarAsync();
        return value?.ToString() switch
        {
            "TABLE" => DbObjectType.Table,
            "VIEW" => DbObjectType.View,
            _ => throw new InvalidOperationException($"DB-Objekt nicht gefunden: {reference.DisplayName}")
        };
    }

    private static async Task<List<DbColumnMetadata>> ReadColumnsOracleAsync(OracleConnection connection, DbObjectReference reference)
    {
        const string sql = """
SELECT COLUMN_NAME,
       DATA_TYPE,
       DATA_LENGTH,
       DATA_PRECISION,
       DATA_SCALE,
       NULLABLE,
       COLUMN_ID
FROM ALL_TAB_COLUMNS
WHERE OWNER = :owner
  AND TABLE_NAME = :objectName
ORDER BY COLUMN_ID
""";

        await using var command = CreateOracleCommand(connection, sql);
        command.Parameters.Add("owner", OracleDbType.Varchar2, reference.Owner, ParameterDirection.Input);
        command.Parameters.Add("objectName", OracleDbType.Varchar2, reference.ObjectName, ParameterDirection.Input);

        var columns = new List<DbColumnMetadata>();
        await using var reader = await command.ExecuteReaderAsync();
        while (await reader.ReadAsync())
        {
            columns.Add(new DbColumnMetadata(
                reader.GetString(0),
                reader.GetString(1),
                reader.IsDBNull(2) ? null : Convert.ToInt32(reader.GetDecimal(2)),
                reader.IsDBNull(3) ? null : Convert.ToInt32(reader.GetDecimal(3)),
                reader.IsDBNull(4) ? null : Convert.ToInt32(reader.GetDecimal(4)),
                string.Equals(reader.GetString(5), "N", StringComparison.OrdinalIgnoreCase) is false,
                reader.IsDBNull(6) ? columns.Count + 1 : Convert.ToInt32(reader.GetDecimal(6))));
        }

        return columns;
    }

    private static async Task<HashSet<string>> ReadPrimaryKeyColumnsOracleAsync(OracleConnection connection, DbObjectReference reference)
    {
        const string sql = """
SELECT acc.COLUMN_NAME
FROM ALL_CONSTRAINTS ac
JOIN ALL_CONS_COLUMNS acc
  ON ac.OWNER = acc.OWNER
 AND ac.CONSTRAINT_NAME = acc.CONSTRAINT_NAME
WHERE ac.OWNER = :owner
  AND ac.TABLE_NAME = :objectName
  AND ac.CONSTRAINT_TYPE = 'P'
ORDER BY acc.POSITION
""";

        await using var command = CreateOracleCommand(connection, sql);
        command.Parameters.Add("owner", OracleDbType.Varchar2, reference.Owner, ParameterDirection.Input);
        command.Parameters.Add("objectName", OracleDbType.Varchar2, reference.ObjectName, ParameterDirection.Input);

        var columns = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        await using var reader = await command.ExecuteReaderAsync();
        while (await reader.ReadAsync())
        {
            columns.Add(reader.GetString(0));
        }

        return columns;
    }

    private static void InferPrimaryKey(IEnumerable<DbColumnMetadata> columns, HashSet<string> primaryKeyColumns)
    {
        var fallback = columns.FirstOrDefault(column => column.ColumnName.EndsWith("ID", StringComparison.OrdinalIgnoreCase));
        if (fallback is not null)
        {
            primaryKeyColumns.Add(fallback.ColumnName);
        }
    }

    private static async Task<List<DbForeignKeyMetadata>> ReadForeignKeysForObjectOracleAsync(OracleConnection connection, DbObjectReference reference, DbObjectType objectType)
    {
        if (objectType == DbObjectType.Table)
        {
            return await ReadForeignKeysOracleAsync(connection, reference, sourceObjectName: reference.ObjectName);
        }

        var baseTableName = TryGetBaseTableName(reference.ObjectName);
        if (string.IsNullOrWhiteSpace(baseTableName))
        {
            return [];
        }

        var baseReference = new DbObjectReference(reference.Owner, baseTableName);
        var baseTableExists = await ObjectExistsOracleAsync(connection, baseReference, DbObjectType.Table);
        if (!baseTableExists)
        {
            return [];
        }

        return await ReadForeignKeysOracleAsync(connection, baseReference, sourceObjectName: reference.ObjectName);
    }

    private static async Task<List<DbForeignKeyMetadata>> ReadForeignKeysOracleAsync(OracleConnection connection, DbObjectReference constraintReference, string sourceObjectName)
    {
        const string sql = """
SELECT local_cols.COLUMN_NAME,
       local_cols.POSITION,
       ref_constraints.OWNER AS REFERENCED_OWNER,
       ref_constraints.TABLE_NAME AS REFERENCED_TABLE_NAME,
       ref_cols.COLUMN_NAME AS REFERENCED_COLUMN_NAME
FROM ALL_CONSTRAINTS local_constraints
JOIN ALL_CONS_COLUMNS local_cols
  ON local_constraints.OWNER = local_cols.OWNER
 AND local_constraints.CONSTRAINT_NAME = local_cols.CONSTRAINT_NAME
JOIN ALL_CONSTRAINTS ref_constraints
  ON local_constraints.R_OWNER = ref_constraints.OWNER
 AND local_constraints.R_CONSTRAINT_NAME = ref_constraints.CONSTRAINT_NAME
JOIN ALL_CONS_COLUMNS ref_cols
  ON ref_constraints.OWNER = ref_cols.OWNER
 AND ref_constraints.CONSTRAINT_NAME = ref_cols.CONSTRAINT_NAME
 AND local_cols.POSITION = ref_cols.POSITION
WHERE local_constraints.OWNER = :owner
  AND local_constraints.TABLE_NAME = :objectName
  AND local_constraints.CONSTRAINT_TYPE = 'R'
ORDER BY local_cols.POSITION
""";

        await using var command = CreateOracleCommand(connection, sql);
        command.Parameters.Add("owner", OracleDbType.Varchar2, constraintReference.Owner, ParameterDirection.Input);
        command.Parameters.Add("objectName", OracleDbType.Varchar2, constraintReference.ObjectName, ParameterDirection.Input);

        var rawForeignKeys = new List<(string ColumnName, int ColumnPosition, string ReferencedOwner, string ReferencedObjectName, string ReferencedColumnName)>();
        await using var reader = await command.ExecuteReaderAsync();
        while (await reader.ReadAsync())
        {
            rawForeignKeys.Add((
                reader.GetString(0),
                reader.IsDBNull(1) ? rawForeignKeys.Count + 1 : Convert.ToInt32(reader.GetDecimal(1)),
                reader.GetString(2),
                reader.GetString(3),
                reader.GetString(4)));
        }

        var foreignKeys = new List<DbForeignKeyMetadata>();
        foreach (var foreignKey in rawForeignKeys)
        {
            foreignKeys.Add(new DbForeignKeyMetadata(
                foreignKey.ColumnName,
                foreignKey.ColumnPosition,
                sourceObjectName,
                constraintReference.ObjectName,
                foreignKey.ReferencedOwner,
                foreignKey.ReferencedObjectName,
                foreignKey.ReferencedColumnName,
                await ReadColumnsOracleAsync(connection, new DbObjectReference(foreignKey.ReferencedOwner, foreignKey.ReferencedObjectName))));
        }

        return foreignKeys;
    }

    private static async Task<bool> ObjectExistsOracleAsync(OracleConnection connection, DbObjectReference reference, DbObjectType objectType)
    {
        const string sql = """
SELECT 1
FROM ALL_OBJECTS
WHERE OWNER = :owner
  AND OBJECT_NAME = :objectName
  AND OBJECT_TYPE = :objectType
FETCH FIRST 1 ROWS ONLY
""";

        await using var command = CreateOracleCommand(connection, sql);
        command.Parameters.Add("owner", OracleDbType.Varchar2, reference.Owner, ParameterDirection.Input);
        command.Parameters.Add("objectName", OracleDbType.Varchar2, reference.ObjectName, ParameterDirection.Input);
        command.Parameters.Add("objectType", OracleDbType.Varchar2, objectType == DbObjectType.Table ? "TABLE" : "VIEW", ParameterDirection.Input);

        var value = await command.ExecuteScalarAsync();
        return value is not null;
    }

    private static async Task<DbObjectType> ReadObjectTypeSqlServerAsync(SqlConnection connection, DbObjectReference reference)
    {
        const string sql = """
SELECT TOP (1) o.type
FROM sys.objects o
JOIN sys.schemas s ON s.schema_id = o.schema_id
WHERE s.name = @schemaName
  AND o.name = @objectName
  AND o.type IN ('U', 'V')
""";

        await using var command = new SqlCommand(sql, connection);
        command.Parameters.AddWithValue("@schemaName", reference.Owner);
        command.Parameters.AddWithValue("@objectName", reference.ObjectName);
        var value = await command.ExecuteScalarAsync();
        return value?.ToString() switch
        {
            "U" => DbObjectType.Table,
            "V" => DbObjectType.View,
            _ => await ReadObjectTypeFromInformationSchemaSqlServerAsync(connection, reference)
        };
    }

    private static async Task<DbObjectType> ReadObjectTypeFromInformationSchemaSqlServerAsync(SqlConnection connection, DbObjectReference reference)
    {
        const string sql = """
SELECT TOP (1) TABLE_TYPE
FROM INFORMATION_SCHEMA.TABLES
WHERE TABLE_SCHEMA = @schemaName
  AND TABLE_NAME = @objectName
""";

        await using var command = new SqlCommand(sql, connection);
        command.Parameters.AddWithValue("@schemaName", reference.Owner);
        command.Parameters.AddWithValue("@objectName", reference.ObjectName);
        var value = await command.ExecuteScalarAsync();
        return value?.ToString() switch
        {
            "BASE TABLE" => DbObjectType.Table,
            "VIEW" => DbObjectType.View,
            _ => throw new InvalidOperationException($"DB-Objekt nicht gefunden: {reference.DisplayName}")
        };
    }

    private static async Task<List<DbColumnMetadata>> ReadColumnsSqlServerAsync(SqlConnection connection, DbObjectReference reference)
    {
        const string sql = """
SELECT c.name,
       t.name,
       c.max_length,
       c.precision,
       c.scale,
       c.is_nullable,
       c.column_id
FROM sys.columns c
JOIN sys.types t ON c.user_type_id = t.user_type_id
JOIN sys.objects o ON c.object_id = o.object_id
JOIN sys.schemas s ON o.schema_id = s.schema_id
WHERE s.name = @schemaName
  AND o.name = @objectName
ORDER BY c.column_id
""";

        await using var command = new SqlCommand(sql, connection);
        command.Parameters.AddWithValue("@schemaName", reference.Owner);
        command.Parameters.AddWithValue("@objectName", reference.ObjectName);

        var columns = new List<DbColumnMetadata>();
        await using var reader = await command.ExecuteReaderAsync();
        while (await reader.ReadAsync())
        {
            var dataType = reader.GetString(1);
            int? maxLength = reader.IsDBNull(2) ? null : reader.GetInt16(2);
            var adjustedLength = maxLength.HasValue && maxLength.Value > 0 && (dataType.Equals("nvarchar", StringComparison.OrdinalIgnoreCase) || dataType.Equals("nchar", StringComparison.OrdinalIgnoreCase))
                ? maxLength.Value / 2
                : maxLength;

            columns.Add(new DbColumnMetadata(
                reader.GetString(0),
                dataType,
                adjustedLength is <= 0 ? (int?)null : adjustedLength,
                reader.IsDBNull(3) ? null : reader.GetByte(3),
                reader.IsDBNull(4) ? null : reader.GetByte(4),
                reader.GetBoolean(5),
                reader.GetInt32(6)));
        }

        return columns;
    }

    private static async Task<HashSet<string>> ReadPrimaryKeyColumnsSqlServerAsync(SqlConnection connection, DbObjectReference reference)
    {
        const string sql = """
SELECT c.name
FROM sys.indexes i
JOIN sys.index_columns ic ON i.object_id = ic.object_id AND i.index_id = ic.index_id
JOIN sys.columns c ON ic.object_id = c.object_id AND ic.column_id = c.column_id
JOIN sys.objects o ON i.object_id = o.object_id
JOIN sys.schemas s ON o.schema_id = s.schema_id
WHERE i.is_primary_key = 1
  AND s.name = @schemaName
  AND o.name = @objectName
ORDER BY ic.key_ordinal
""";

        await using var command = new SqlCommand(sql, connection);
        command.Parameters.AddWithValue("@schemaName", reference.Owner);
        command.Parameters.AddWithValue("@objectName", reference.ObjectName);

        var columns = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        await using var reader = await command.ExecuteReaderAsync();
        while (await reader.ReadAsync())
        {
            columns.Add(reader.GetString(0));
        }

        return columns;
    }

    private static async Task<List<DbForeignKeyMetadata>> ReadForeignKeysForObjectSqlServerAsync(SqlConnection connection, DbObjectReference reference, DbObjectType objectType)
    {
        if (objectType == DbObjectType.Table)
        {
            return await ReadForeignKeysSqlServerAsync(connection, reference, reference.ObjectName);
        }

        var baseTableName = TryGetBaseTableName(reference.ObjectName);
        if (string.IsNullOrWhiteSpace(baseTableName))
        {
            return [];
        }

        var baseReference = new DbObjectReference(reference.Owner, baseTableName);
        var baseTableExists = await ObjectExistsSqlServerAsync(connection, baseReference, DbObjectType.Table);
        if (!baseTableExists)
        {
            return [];
        }

        return await ReadForeignKeysSqlServerAsync(connection, baseReference, reference.ObjectName);
    }

    private static async Task<List<DbForeignKeyMetadata>> ReadForeignKeysSqlServerAsync(SqlConnection connection, DbObjectReference constraintReference, string sourceObjectName)
    {
        const string sql = """
SELECT parent_col.name,
       fkc.constraint_column_id,
       ref_schema.name,
       ref_obj.name,
       ref_col.name
FROM sys.foreign_key_columns fkc
JOIN sys.objects parent_obj ON fkc.parent_object_id = parent_obj.object_id
JOIN sys.schemas parent_schema ON parent_obj.schema_id = parent_schema.schema_id
JOIN sys.columns parent_col ON parent_col.object_id = fkc.parent_object_id AND parent_col.column_id = fkc.parent_column_id
JOIN sys.objects ref_obj ON fkc.referenced_object_id = ref_obj.object_id
JOIN sys.schemas ref_schema ON ref_obj.schema_id = ref_schema.schema_id
JOIN sys.columns ref_col ON ref_col.object_id = fkc.referenced_object_id AND ref_col.column_id = fkc.referenced_column_id
WHERE parent_schema.name = @schemaName
  AND parent_obj.name = @objectName
ORDER BY fkc.constraint_column_id
""";

        await using var command = new SqlCommand(sql, connection);
        command.Parameters.AddWithValue("@schemaName", constraintReference.Owner);
        command.Parameters.AddWithValue("@objectName", constraintReference.ObjectName);

        var rawForeignKeys = new List<(string ColumnName, int ColumnPosition, string ReferencedOwner, string ReferencedObjectName, string ReferencedColumnName)>();
        await using (var reader = await command.ExecuteReaderAsync())
        {
            while (await reader.ReadAsync())
            {
                rawForeignKeys.Add((
                    reader.GetString(0),
                    reader.GetInt32(1),
                    reader.GetString(2),
                    reader.GetString(3),
                    reader.GetString(4)));
            }
        }

        var foreignKeys = new List<DbForeignKeyMetadata>();
        foreach (var foreignKey in rawForeignKeys)
        {
            foreignKeys.Add(new DbForeignKeyMetadata(
                foreignKey.ColumnName,
                foreignKey.ColumnPosition,
                sourceObjectName,
                constraintReference.ObjectName,
                foreignKey.ReferencedOwner,
                foreignKey.ReferencedObjectName,
                foreignKey.ReferencedColumnName,
                await ReadColumnsSqlServerAsync(connection, new DbObjectReference(foreignKey.ReferencedOwner, foreignKey.ReferencedObjectName))));
        }

        return foreignKeys;
    }

    private static async Task<bool> ObjectExistsSqlServerAsync(SqlConnection connection, DbObjectReference reference, DbObjectType objectType)
    {
        const string sql = """
SELECT TOP (1) 1
FROM sys.objects o
JOIN sys.schemas s ON s.schema_id = o.schema_id
WHERE s.name = @schemaName
  AND o.name = @objectName
  AND o.type = @objectType
""";

        await using var command = new SqlCommand(sql, connection);
        command.Parameters.AddWithValue("@schemaName", reference.Owner);
        command.Parameters.AddWithValue("@objectName", reference.ObjectName);
        command.Parameters.AddWithValue("@objectType", objectType == DbObjectType.Table ? "U" : "V");
        var value = await command.ExecuteScalarAsync();
        return value is not null;
    }

    private static string? TryGetBaseTableName(string objectName)
    {
        if (objectName.StartsWith("V_", StringComparison.OrdinalIgnoreCase))
        {
            return objectName[2..];
        }

        return null;
    }

    private static OracleCommand CreateOracleCommand(OracleConnection connection, string sql)
    {
        var command = connection.CreateCommand();
        command.BindByName = true;
        command.CommandText = sql;
        return command;
    }
}

internal sealed record DbObjectMetadata(string Owner, string ObjectName, DbObjectType ObjectType, IReadOnlyList<DbColumnMetadata> Columns, HashSet<string> PrimaryKeyColumns, IReadOnlyList<DbForeignKeyMetadata> ForeignKeys, DataProvider Provider);
internal sealed record DbColumnMetadata(string ColumnName, string DataType, int? Length, int? Precision, int? Scale, bool IsNullable, int Position)
{
    public bool Required => !IsNullable;
}

internal sealed record DbForeignKeyMetadata(
    string ColumnName,
    int ColumnPosition,
    string SourceObjectName,
    string ConstraintObjectName,
    string ReferencedOwner,
    string ReferencedObjectName,
    string ReferencedColumnName,
    IReadOnlyList<DbColumnMetadata> ReferencedColumns);

internal sealed record DbObjectReference(string Owner, string ObjectName)
{
    public string DisplayName => $"{Owner}.{ObjectName}";

    public static DbObjectReference Parse(string value, string? defaultOwner, DataProvider provider)
    {
        var trimmed = value.Trim();
        if (string.IsNullOrWhiteSpace(trimmed))
        {
            throw new InvalidOperationException("DB-Objektname ist leer.");
        }

        var parts = trimmed.Split('.', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries);
        return parts.Length switch
        {
            1 when !string.IsNullOrWhiteSpace(defaultOwner) => new DbObjectReference(defaultOwner!, DbIdentifier.NormalizeForProvider(parts[0], provider)),
            1 => throw new InvalidOperationException("Fuer unqualifizierte DB-Objekte muss in dbcontext.json ein Schema gesetzt sein."),
            2 => new DbObjectReference(DbIdentifier.NormalizeForProvider(parts[0], provider), DbIdentifier.NormalizeForProvider(parts[1], provider)),
            _ => throw new InvalidOperationException($"Ungueltiger DB-Objektname: {value}")
        };
    }
}

internal sealed record DbContextSettingsFile
{
    [JsonPropertyName("connectionString")]
    public string ConnectionString { get; init; } = string.Empty;

    [JsonPropertyName("provider")]
    public string? Provider { get; init; }

    [JsonPropertyName("schema")]
    public string? Schema { get; init; }

    [JsonPropertyName("dbObjects")]
    public List<string> DbObjectNames { get; init; } = [];
}

internal enum DbObjectType
{
    Table,
    View
}

internal enum DataProvider
{
    Oracle,
    SqlServer
}

internal static class DbIdentifier
{
    public static string Normalize(string? rawIdentifier)
        => string.IsNullOrWhiteSpace(rawIdentifier)
            ? string.Empty
            : rawIdentifier.Trim().Trim('"').Replace("\"", string.Empty, StringComparison.Ordinal).ToUpperInvariant();

    public static string NormalizeForProvider(string? rawIdentifier, DataProvider provider)
        => provider == DataProvider.SqlServer
            ? Preserve(rawIdentifier)
            : Normalize(rawIdentifier);

    public static string Preserve(string? rawIdentifier)
        => string.IsNullOrWhiteSpace(rawIdentifier)
            ? string.Empty
            : rawIdentifier.Trim().Trim('"').Replace("\"", string.Empty, StringComparison.Ordinal);
}

internal sealed class Scaffolder(IReadOnlyList<ScaffoldDefinition> definitions, string outputRoot, string connectionString, DataProvider provider)
{
    private readonly List<string> _writtenFiles = [];
    private const string AppFolder = "App";
    private const string AppProjectName = "Itp.App.Web";
    private static readonly bool GenerateEntityPagesFromDbObjects = false;

    public IReadOnlyList<string> Generate()
    {
        AppLog.Info($"Generiere Dateien fuer {definitions.Count} Definition(en).");
        Write(string.Empty, $"{AppProjectName}.slnx", Templates.RenderSolutionFile(Path.Combine(AppFolder, $"{AppProjectName}.csproj")));
        Write(AppFolder, $"{AppProjectName}.csproj", Templates.RenderBlazorProjectFile(provider));
        Write(AppFolder, "appsettings.json", Templates.RenderAppSettings(connectionString));
        Write(Path.Combine(AppFolder, "wwwroot"), "app.css", Templates.RenderAppCss());
        Write(Path.Combine(AppFolder, "wwwroot"), "download.js", Templates.RenderDownloadJs());
        Write(Path.Combine(AppFolder, "Components"), "App.razor", Templates.RenderHostApp());
        Write(Path.Combine(AppFolder, "Components"), "Routes.razor", Templates.RenderRoutes());
        Write(Path.Combine(AppFolder, "Components"), "_Imports.razor", Templates.RenderImports());
        Write(Path.Combine(AppFolder, "Web", "Components"), "_Imports.razor", Templates.RenderImports());
        Write(Path.Combine(AppFolder, "Web", "Services"), "GridExportSupport.cs", Templates.RenderGridExportSupport());
        Write(Path.Combine(AppFolder, "Web", "Services"), "GridExportService.cs", Templates.RenderGridExportService());
        Write(Path.Combine(AppFolder, "Web", "Services"), "FileDownloadService.cs", Templates.RenderFileDownloadService());
        var generatedDefinitions = new List<ScaffoldDefinition>(definitions.Count);

        foreach (var definition in definitions)
        {
            try
            {
                AppLog.Info($"Generiere Feature-Dateien fuer {definition.FeatureNamePlural} ({definition.Route}).");
                Write(Path.Combine(AppFolder, "Dal", "Entities"), $"{definition.EntityClassName}.cs", Templates.RenderEntity(definition, useView: false));

                if (!string.IsNullOrWhiteSpace(definition.ViewClassName) && !string.IsNullOrWhiteSpace(definition.ViewName))
                {
                    Write(Path.Combine(AppFolder, "Dal", "Entities"), $"{definition.ViewClassName}.cs", Templates.RenderEntity(definition, useView: true));
                }

                Write(Path.Combine(AppFolder, "Dal", "Configurations"), $"{definition.EntityClassName}Configuration.cs", Templates.RenderConfiguration(definition, useView: false));

                if (!string.IsNullOrWhiteSpace(definition.ViewClassName) && !string.IsNullOrWhiteSpace(definition.ViewName))
                {
                    Write(Path.Combine(AppFolder, "Dal", "Configurations"), $"{definition.ViewClassName}Configuration.cs", Templates.RenderConfiguration(definition, useView: true));
                }

                Write(Path.Combine(AppFolder, "Bll", "Models"), $"{definition.ModelClassName}.cs", Templates.RenderModel(definition));

                if (definition.Lookups.Count > 0)
                {
                    Write(Path.Combine(AppFolder, "Bll", "Models"), $"{definition.LookupOptionsClassName}.cs", Templates.RenderLookupOptions(definition));
                }

                Write(Path.Combine(AppFolder, "Bll", "Interfaces"), $"{definition.ServiceInterfaceName}.cs", Templates.RenderInterface(definition));
                Write(Path.Combine(AppFolder, "Bll", "Services"), $"{definition.ServiceClassName}.cs", Templates.RenderService(definition));

                if (GenerateEntityPagesFromDbObjects)
                {
                    Write(Path.Combine(AppFolder, "Web", "Components", "Pages"), $"{definition.PageClassName}.razor", Templates.RenderPage(definition));
                    Write(Path.Combine(AppFolder, "Web", "Components", "Pages"), $"{definition.PageClassName}.razor.cs", Templates.RenderPageCodeBehind(definition));
                    Write(Path.Combine(AppFolder, "Web", "Components", "Pages"), $"{definition.EditDialogClassName}.razor", Templates.RenderDialog(definition));
                    Write(Path.Combine(AppFolder, "Web", "Components", "Pages"), $"{definition.EditDialogClassName}.razor.cs", Templates.RenderDialogCodeBehind(definition));
                }

                generatedDefinitions.Add(definition);
            }
            catch (Exception ex)
            {
                AppLog.Error($"Feature-Generierung uebersprungen fuer {definition.SourceObjectName}: {ex.Message}");
            }
        }

        var primaryEntityNames = generatedDefinitions
            .SelectMany(definition => new[] { definition.EntityClassName, definition.ViewClassName })
            .Where(name => !string.IsNullOrWhiteSpace(name))
            .ToHashSet(StringComparer.Ordinal);

        var lookupEntities = generatedDefinitions
            .SelectMany(definition => definition.Lookups)
            .Where(lookup => !primaryEntityNames.Contains(lookup.EntityClassName))
            .GroupBy(lookup => new { lookup.EntityClassName, lookup.TableName, lookup.IdPropertyName, lookup.TextPropertyName })
            .Select(group => group.First())
            .ToList();

        AppLog.Info($"Lookup-Entitaeten nach Deduplikation: {lookupEntities.Count}");

        foreach (var lookup in lookupEntities)
        {
            Write(Path.Combine(AppFolder, "Dal", "Entities"), $"{lookup.EntityClassName}.cs", Templates.RenderLookupEntity(lookup));
        }

        foreach (var lookup in lookupEntities)
        {
            Write(Path.Combine(AppFolder, "Dal", "Configurations"), $"{lookup.EntityClassName}Configuration.cs", Templates.RenderLookupConfiguration(lookup));
        }

        Write(Path.Combine(AppFolder, "Bll", "Models"), "LookupItemModel.cs", Templates.RenderLookupItemModel());
        Write(AppFolder, "Program.cs", Templates.RenderBlazorProgram(generatedDefinitions, provider));
        Write(Path.Combine(AppFolder, "Dal"), "AppDbContext.cs", Templates.RenderAppDbContext(generatedDefinitions, lookupEntities));

        IReadOnlyList<ScaffoldDefinition> definitionsForAutoUi = GenerateEntityPagesFromDbObjects ? generatedDefinitions : Array.Empty<ScaffoldDefinition>();
        Write(Path.Combine(AppFolder, "Web", "Components", "Layout"), "NavLayout.razor", Templates.RenderNavLayout(definitionsForAutoUi));
        Write(Path.Combine(AppFolder, "Web", "Components", "Layout"), "NavLayout.razor.cs", Templates.RenderNavLayoutCodeBehind());
        Write(Path.Combine(AppFolder, "Web", "Components", "Layout"), "MainLayout.razor", Templates.RenderMainLayout());
        Write(Path.Combine(AppFolder, "Web", "Components", "Layout"), "MainLayout.razor.cs", Templates.RenderMainLayoutCodeBehind());
        Write(Path.Combine(AppFolder, "Web", "Components", "Pages"), "Home.razor", Templates.RenderHomePage(definitionsForAutoUi));
        Write(Path.Combine(AppFolder, "Web", "Components", "Pages"), "Error.razor", Templates.RenderErrorPage());
        Write(string.Empty, "Integration.md", Templates.RenderIntegrationNotes(generatedDefinitions, lookupEntities));

        return _writtenFiles;
    }

    private void Write(string relativeDirectory, string fileName, string content)
    {
        var directory = string.IsNullOrWhiteSpace(relativeDirectory) ? outputRoot : Path.Combine(outputRoot, relativeDirectory);
        Directory.CreateDirectory(directory);

        var path = Path.Combine(directory, fileName);
        File.WriteAllText(path, content.ReplaceLineEndings("\r\n"), Encoding.UTF8);
        AppLog.Info($"Datei geschrieben: {path}");
        _writtenFiles.Add(path);
    }
}

internal static partial class Templates
{
    public static string RenderSolutionFile(string projectPath)
    {
        var normalizedProjectPath = projectPath.Replace('\\', '/');
        return $$"""
<Solution>
  <Project Path="{{normalizedProjectPath}}" />
</Solution>
""";
    }

    public static string RenderBlazorProjectFile(DataProvider provider)
    {
        var providerPackages = provider == DataProvider.SqlServer
            ? """
    <PackageReference Include="Microsoft.EntityFrameworkCore.SqlServer" Version="10.0.0" />
"""
            : """
    <PackageReference Include="Oracle.EntityFrameworkCore" Version="10.23.26100" />
    <PackageReference Include="Oracle.ManagedDataAccess.Core" Version="23.26.100" />
""";

        return """
<Project Sdk="Microsoft.NET.Sdk.Web">

  <PropertyGroup>
    <TargetFramework>net10.0</TargetFramework>
    <Nullable>enable</Nullable>
    <ImplicitUsings>enable</ImplicitUsings>
    <RootNamespace>Itp.App</RootNamespace>
    <AssemblyName>Itp.App.Web</AssemblyName>
  </PropertyGroup>

  <ItemGroup>
    <PackageReference Include="Microsoft.EntityFrameworkCore.Relational" Version="10.0.0" />
    <PackageReference Include="MudBlazor" Version="8.9.0" />
""" + providerPackages + """
  </ItemGroup>

</Project>
""";
    }

    public static string RenderBlazorProgram(IReadOnlyList<ScaffoldDefinition> definitions, DataProvider provider)
    {
        var providerStatement = provider == DataProvider.SqlServer
            ? "options.UseSqlServer(connectionString);"
            : "options.UseOracle(connectionString);";

        var serviceRegistrations = $$"""
builder.Services.AddMudServices();
builder.Services.AddDbContext<AppDbContext>(options =>
{
    var connectionString = builder.Configuration.GetConnectionString("AppDbContext")
        ?? throw new InvalidOperationException("ConnectionStrings:AppDbContext fehlt.");
    {{providerStatement}}
});
builder.Services.AddScoped<IGridExportService, GridExportService>();
builder.Services.AddScoped<IFileDownloadService, FileDownloadService>();
""";

        serviceRegistrations += string.Join(Environment.NewLine, definitions.Select(definition =>
            $"builder.Services.AddScoped<{definition.ServiceInterfaceName}, {definition.ServiceClassName}>();"));

        return $$"""
using Itp.App.Bll.Interfaces;
using Itp.App.Bll.Services;
using Itp.App.Dal;
using Itp.App.Web.Services;
using Microsoft.EntityFrameworkCore;
using MudBlazor.Services;

var builder = WebApplication.CreateBuilder(args);

builder.Services.AddRazorComponents()
    .AddInteractiveServerComponents();
{{serviceRegistrations}}

var app = builder.Build();

if (!app.Environment.IsDevelopment())
{
    app.UseExceptionHandler("/error");
    app.UseHsts();
}

app.UseHttpsRedirection();
app.UseAntiforgery();
app.UseStaticFiles();

app.MapRazorComponents<Itp.App.Components.App>()
    .AddInteractiveServerRenderMode();

app.Run();
""";
    }

    public static string RenderAppSettings(string connectionString)
    {
        var escapedConnectionString = JsonSerializer.Serialize(connectionString);

        return $$"""
{
  "AppSettings": {
    "BaseHref": "/appng/"
  },
  "ConnectionStrings": {
    "AppDbContext": {{escapedConnectionString}}
  },
  "Logging": {
    "LogLevel": {
      "Default": "Information",
      "Microsoft": "Warning",
      "Microsoft.AspNetCore": "Warning"
    }
  },
  "Serilog": {
    "Using": [ "Serilog.Sinks.Console" ],
    "MinimumLevel": {
      "Default": "Information",
      "Override": {
        "Microsoft": "Warning",
        "Microsoft.AspNetCore": "Warning"
      }
    },
    "WriteTo": [
      {
        "Name": "Console"
      }
    ]
  },
  "AllowedHosts": "*"
}
""";
    }

    public static string RenderAppCss()
    {
        return """
html, body {
    font-family: Arial, sans-serif;
}

main {
    min-height: 100vh;
}
""";
    }

    public static string RenderDownloadJs()
    {
        return """
window.downloadFileFromBytes = (fileName, contentType, base64Content) => {
    const link = document.createElement("a");
    link.download = fileName;
    link.href = `data:${contentType};base64,${base64Content}`;
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
};
""";
    }

    public static string RenderHostApp()
    {
        return """
@using static Microsoft.AspNetCore.Components.Web.RenderMode

<!DOCTYPE html>
<html lang="de">
<head>
    <meta charset="utf-8" />
    <meta name="viewport" content="width=device-width, initial-scale=1.0" />
    <base href="/" />
    <link rel="stylesheet" href="_content/MudBlazor/MudBlazor.min.css" />
    <link rel="stylesheet" href="app.css" />
    <HeadOutlet @rendermode="@(new InteractiveServerRenderMode(prerender: false))" />
</head>
<body>
    <Routes @rendermode="@(new InteractiveServerRenderMode(prerender: false))" />
    <script src="_content/MudBlazor/MudBlazor.min.js"></script>
    <script src="_framework/blazor.web.js"></script>
    <script src="download.js"></script>
</body>
</html>
""";
    }

    public static string RenderRoutes()
    {
        return """
@using Itp.App.Web.Components.Layout
@using static Microsoft.AspNetCore.Components.Web.RenderMode

<Router AppAssembly="@typeof(Program).Assembly">
    <Found Context="routeData">
        <RouteView RouteData="@routeData" DefaultLayout="@typeof(MainLayout)" />
        <FocusOnNavigate RouteData="@routeData" Selector="h1" />
    </Found>
</Router>
""";
    }

    public static string RenderImports()
    {
        return """
@using System.Net.Http
@using Microsoft.AspNetCore.Components.Forms
@using Microsoft.AspNetCore.Components.Routing
@using Microsoft.AspNetCore.Components.Web
@using Microsoft.JSInterop
@using MudBlazor
@using Itp.App.Bll.Models
@using Itp.App.Web.Services
""";
    }

    public static string RenderAppDbContext(IReadOnlyList<ScaffoldDefinition> definitions, IReadOnlyList<LookupDefinition> lookupEntities)
    {
        var dbSetLines = new List<string>();
        var usedDbSetPropertyNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        foreach (var definition in definitions)
        {
            var propertyName = BuildUniqueMemberName(definition.FeatureNamePlural, usedDbSetPropertyNames);
            dbSetLines.Add($"    public DbSet<{definition.EntityClassName}> {propertyName} => Set<{definition.EntityClassName}>();");
        }

        foreach (var definition in definitions.Where(definition => !string.IsNullOrWhiteSpace(definition.ViewClassName)))
        {
            var propertyName = BuildUniqueMemberName(definition.FeatureNamePlural + "View", usedDbSetPropertyNames);
            dbSetLines.Add($"    public DbSet<{definition.ViewClassName}> {propertyName} => Set<{definition.ViewClassName}>();");
        }

        foreach (var lookup in lookupEntities.DistinctBy(lookup => lookup.EntityClassName))
        {
            var propertyName = BuildUniqueMemberName(lookup.EntityClassName + "Lookup", usedDbSetPropertyNames);
            dbSetLines.Add($"    public DbSet<{lookup.EntityClassName}> {propertyName} => Set<{lookup.EntityClassName}>();");
        }

        var configurations = definitions
            .Select(definition => $"        modelBuilder.ApplyConfiguration(new {definition.EntityClassName}Configuration());")
            .Distinct(StringComparer.Ordinal)
            .ToList();

        configurations.AddRange(definitions
            .Where(definition => !string.IsNullOrWhiteSpace(definition.ViewClassName))
            .Select(definition => $"        modelBuilder.ApplyConfiguration(new {definition.ViewClassName}Configuration());")
            .Distinct(StringComparer.Ordinal));

        configurations.AddRange(lookupEntities
            .DistinctBy(lookup => lookup.EntityClassName)
            .Select(lookup => $"        modelBuilder.ApplyConfiguration(new {lookup.EntityClassName}Configuration());"));

        configurations = configurations
            .Distinct(StringComparer.Ordinal)
            .ToList();

        return $$"""
using Itp.App.Dal.Configurations;
using Itp.App.Dal.Entities;
using Microsoft.EntityFrameworkCore;

namespace Itp.App.Dal;

public sealed class AppDbContext(DbContextOptions<AppDbContext> options) : DbContext(options)
{
{{string.Join(Environment.NewLine, dbSetLines)}}

    protected override void OnModelCreating(ModelBuilder modelBuilder)
    {
{{string.Join(Environment.NewLine, configurations)}}
    }
}
""";
    }

    public static string RenderGridExportSupport()
    {
        return """
using System.Text;

namespace Itp.App.Web.Services;

public enum GridExportFormat
{
    Csv,
    Excel,
    Pdf
}

public sealed class GridExportRequest<TItem>
{
    public string BaseFileName { get; init; } = "export";
    public string Title { get; init; } = string.Empty;
    public string WorksheetName { get; init; } = string.Empty;
    public IReadOnlyList<GridExportColumnDefinition<TItem>> Columns { get; init; } = [];
    public IReadOnlyList<TItem> Items { get; init; } = [];
}

public sealed class GridExportColumnDefinition<TItem>
{
    public string Header { get; init; } = string.Empty;
    public int WidthWeight { get; init; }
    public required Func<TItem, string> ValueSelector { get; init; }
}

public sealed class GridExportDocument
{
    public string FileName { get; init; } = "export.csv";
    public string ContentType { get; init; } = "text/csv";
    public byte[] Content { get; init; } = [];
}

public interface IGridExportService
{
    GridExportDocument Export<TItem>(GridExportRequest<TItem> request, GridExportFormat format);
}

public interface IFileDownloadService
{
    Task DownloadAsync(GridExportDocument document, CancellationToken cancellationToken = default);
}
""";
    }

    public static string RenderGridExportService()
    {
        return """
using System.Text;

namespace Itp.App.Web.Services;

public sealed class GridExportService : IGridExportService
{
    public GridExportDocument Export<TItem>(GridExportRequest<TItem> request, GridExportFormat format)
    {
        var lines = new List<string>
        {
            string.Join(';', request.Columns.Select(column => Escape(column.Header)))
        };

        foreach (var item in request.Items)
        {
            lines.Add(string.Join(';', request.Columns.Select(column => Escape(column.ValueSelector(item)))));
        }

        var content = Encoding.UTF8.GetBytes(string.Join(Environment.NewLine, lines));
        var extension = format switch
        {
            GridExportFormat.Excel => "xlsx",
            GridExportFormat.Pdf => "pdf",
            _ => "csv"
        };

        var contentType = format switch
        {
            GridExportFormat.Excel => "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            GridExportFormat.Pdf => "application/pdf",
            _ => "text/csv"
        };

        return new GridExportDocument
        {
            FileName = $"{request.BaseFileName}.{extension}",
            ContentType = contentType,
            Content = content
        };
    }

    private static string Escape(string? value)
    {
        var text = value ?? string.Empty;
        return "\"" + text.Replace("\"", "\"\"") + "\"";
    }
}
""";
    }

    public static string RenderFileDownloadService()
    {
        return """
using Microsoft.JSInterop;

namespace Itp.App.Web.Services;

public sealed class FileDownloadService(IJSRuntime jsRuntime) : IFileDownloadService
{
    public Task DownloadAsync(GridExportDocument document, CancellationToken cancellationToken = default)
    {
        var base64 = Convert.ToBase64String(document.Content);
        return jsRuntime.InvokeVoidAsync("downloadFileFromBytes", cancellationToken, document.FileName, document.ContentType, base64).AsTask();
    }
}
""";
    }

    public static string RenderEntity(ScaffoldDefinition definition, bool useView)
    {
        var className = useView ? definition.ViewClassName : definition.EntityClassName;
        var fields = definition.Fields.Where(field => useView ? field.InView : field.InEntity);

        return $$"""
namespace Itp.App.Dal.Entities;

public sealed class {{className}}
{
{{RenderProperties(fields, 4)}}
}
""";
    }

    public static string RenderLookupEntity(LookupDefinition lookup)
    {
        return $$"""
namespace Itp.App.Dal.Entities;

public sealed class {{lookup.EntityClassName}}
{
    public int {{lookup.IdPropertyName}} { get; set; }
    public string? {{lookup.TextPropertyName}} { get; set; }
}
""";
    }

    public static string RenderConfiguration(ScaffoldDefinition definition, bool useView)
    {
        var className = useView ? definition.ViewClassName : definition.EntityClassName;
        var objectName = useView ? definition.ViewName : definition.TableName;
        var mapMethod = useView || definition.SourceObjectType == DbObjectType.View ? "ToView" : "ToTable";
        var fields = definition.Fields.Where(field => useView ? field.InView : field.InEntity).ToList();
        var body = new StringBuilder();
        body.AppendLine($"        builder.{mapMethod}(\"{objectName}\");");
        body.AppendLine($"        builder.HasKey(x => x.{definition.KeyPropertyName});");
        body.AppendLine();

        foreach (var field in fields)
        {
            body.AppendLine($"        {RenderPropertyConfiguration(field, useView)}");
        }

        return $$"""
using Itp.App.Dal.Entities;
using Microsoft.EntityFrameworkCore;
using Microsoft.EntityFrameworkCore.Metadata.Builders;

namespace Itp.App.Dal.Configurations;

public sealed class {{className}}Configuration : IEntityTypeConfiguration<{{className}}>
{
    public void Configure(EntityTypeBuilder<{{className}}> builder)
    {
{{body.ToString().TrimEnd()}}
    }
}
""";
    }

    public static string RenderLookupConfiguration(LookupDefinition lookup)
    {
        return $$"""
using Itp.App.Dal.Entities;
using Microsoft.EntityFrameworkCore;
using Microsoft.EntityFrameworkCore.Metadata.Builders;

namespace Itp.App.Dal.Configurations;

public sealed class {{lookup.EntityClassName}}Configuration : IEntityTypeConfiguration<{{lookup.EntityClassName}}>
{
    public void Configure(EntityTypeBuilder<{{lookup.EntityClassName}}> builder)
    {
        builder.ToTable("{{lookup.TableName}}");
        builder.HasKey(x => x.{{lookup.IdPropertyName}});

        builder.Property(x => x.{{lookup.IdPropertyName}})
            .HasColumnName("{{lookup.ReferencedColumnName}}")
            .ValueGeneratedNever();

        builder.Property(x => x.{{lookup.TextPropertyName}})
            .HasColumnName("{{lookup.TextColumnName}}");
    }
}
""";
    }

    public static string RenderModel(ScaffoldDefinition definition)
    {
        var fields = definition.Fields.Where(field => field.InModel);

        return $$"""
namespace Itp.App.Bll.Models;

public sealed class {{definition.ModelClassName}}
{
{{RenderProperties(fields, 4)}}
}
""";
    }

    public static string RenderLookupItemModel()
    {
        return """
namespace Itp.App.Bll.Models;

public sealed class LookupItemModel
{
    public int Id { get; init; }
    public string Text { get; init; } = string.Empty;
}
""";
    }

    public static string RenderLookupOptions(ScaffoldDefinition definition)
    {
        var body = string.Join(Environment.NewLine, definition.Lookups.Select(lookup => $"    public IReadOnlyList<LookupItemModel> {lookup.Name} {{ get; init; }} = [];"));
        return $$"""
namespace Itp.App.Bll.Models;

public sealed class {{definition.LookupOptionsClassName}}
{
{{body}}
}
""";
    }

    public static string RenderInterface(ScaffoldDefinition definition)
    {
        var lookupMethod = definition.Lookups.Count > 0
            ? $"    Task<{definition.LookupOptionsClassName}> GetLookupOptionsAsync(CancellationToken cancellationToken = default);\n\n"
            : string.Empty;

        return $$"""
using Itp.App.Bll.Models;

namespace Itp.App.Bll.Interfaces;

public interface {{definition.ServiceInterfaceName}}
{
    Task<IReadOnlyList<{{definition.ModelClassName}}>> Get{{definition.FeatureNamePlural}}Async(CancellationToken cancellationToken = default);

{{lookupMethod}}    Task<{{definition.ModelClassName}}> Save{{definition.FeatureNameSingular}}Async({{definition.ModelClassName}} model, CancellationToken cancellationToken = default);

    Task Delete{{definition.FeatureNameSingular}}Async({{RenderKeyParameterType(definition)}} id, CancellationToken cancellationToken = default);
}
""";
    }

    public static string RenderService(ScaffoldDefinition definition)
    {
        var queryUsesView = definition.UsesGeneratedViewQuery && !string.IsNullOrWhiteSpace(definition.ViewClassName) && !string.IsNullOrWhiteSpace(definition.ViewName);
        var queryClass = queryUsesView ? definition.ViewClassName : definition.EntityClassName;
        var queryFields = definition.Fields
            .Where(field => field.InModel && field.Load && (queryUsesView ? field.InView : field.InEntity))
            .ToList();
        AppLog.Info($"Service-Query fuer {definition.SourceObjectName}: {queryClass} mit {queryFields.Count} Feld(ern).");

        var orderField = queryFields.FirstOrDefault(field => field.List && field.FilterMode != FilterMode.None)?.Name
            ?? queryFields.FirstOrDefault(field => field.List)?.Name
            ?? definition.KeyPropertyName;

        var listMappings = string.Join(Environment.NewLine, queryFields
            .Select(field => $"                {field.Name} = {RenderLoadExpression(field)},"));        

        var lookupMethod = definition.Lookups.Count == 0 ? string.Empty : RenderLookupMethod(definition);

        var saveAssignments = string.Join(Environment.NewLine, definition.Fields
            .Where(field => field.InEntity && field.InModel && field.Save && !field.IsKey)
            .Select(field => $"        entity.{field.Name} = {RenderSaveExpression(field)};"));

        var normalizeRequiredHelper = definition.Fields.Any(field => field.InEntity && field.InModel && field.Save && field.IsString && field.Required)
            ? """

    private static string NormalizeRequiredText(string? value, string fieldName, int? maxLength)
    {
        var normalized = NormalizeText(value);
        if (string.IsNullOrWhiteSpace(normalized))
        {
            throw new InvalidOperationException($"{fieldName} ist erforderlich.");
        }

        return maxLength.HasValue && normalized.Length > maxLength.Value
            ? normalized[..maxLength.Value]
            : normalized;
    }
"""
            : string.Empty;

        var templateHelpers = definition.Fields.Any(field => !string.IsNullOrWhiteSpace(field.Template))
            ? """

    private static string BuildTemplate(string template, IReadOnlyDictionary<string, string?> values)
    {
        var result = template;
        foreach (var pair in values)
        {
            result = result.Replace("{" + pair.Key + "}", pair.Value ?? string.Empty, StringComparison.Ordinal);
        }

        return string.Join(" - ", result
            .Split(" - ", StringSplitOptions.TrimEntries | StringSplitOptions.RemoveEmptyEntries)
            .Where(part => !string.IsNullOrWhiteSpace(part)));
    }
"""
            : string.Empty;

        return $$"""
using Itp.App.Bll.Interfaces;
using Itp.App.Bll.Models;
using Itp.App.Dal;
using Itp.App.Dal.Entities;
using Microsoft.EntityFrameworkCore;

namespace Itp.App.Bll.Services;

public sealed class {{definition.ServiceClassName}}(AppDbContext context) : {{definition.ServiceInterfaceName}}
{
    public async Task<IReadOnlyList<{{definition.ModelClassName}}>> Get{{definition.FeatureNamePlural}}Async(CancellationToken cancellationToken = default)
    {
        var rows = await context.Set<{{queryClass}}>()
            .OrderBy(x => x.{{orderField}})
            .ToListAsync(cancellationToken);

        return rows
            .Select(row => new {{definition.ModelClassName}}
            {
{{listMappings}}
            })
            .ToList();
    }

{{lookupMethod}}    public async Task<{{definition.ModelClassName}}> Save{{definition.FeatureNameSingular}}Async({{definition.ModelClassName}} model, CancellationToken cancellationToken = default)
    {
        {{definition.EntityClassName}} entity;

        if ({{RenderIsNewKeyExpression("model." + definition.KeyPropertyName, definition)}})
        {
            entity = new {{definition.EntityClassName}}();
            context.Set<{{definition.EntityClassName}}>().Add(entity);
        }
        else
        {
            entity = await context.Set<{{definition.EntityClassName}}>().FirstOrDefaultAsync(x => x.{{definition.KeyPropertyName}} == model.{{definition.KeyPropertyName}}, cancellationToken)
                ?? throw new InvalidOperationException("{{definition.FeatureNameSingular}} mit Id " + model.{{definition.KeyPropertyName}} + " wurde nicht gefunden.");
        }

{{saveAssignments}}

        await context.SaveChangesAsync(cancellationToken);

        model.{{definition.KeyPropertyName}} = entity.{{definition.KeyPropertyName}};
        return model;
    }

    public async Task Delete{{definition.FeatureNameSingular}}Async({{RenderKeyParameterType(definition)}} id, CancellationToken cancellationToken = default)
    {
        var entity = await context.Set<{{definition.EntityClassName}}>().FirstOrDefaultAsync(x => x.{{definition.KeyPropertyName}} == id, cancellationToken);
        if (entity is null)
        {
            return;
        }

        context.Set<{{definition.EntityClassName}}>().Remove(entity);
        await context.SaveChangesAsync(cancellationToken);
    }

    private static string? NormalizeText(string? value)
        => string.IsNullOrWhiteSpace(value) ? null : value.Trim();
{{normalizeRequiredHelper}}{{templateHelpers}}
}
""";
    }

    public static string RenderNavLayout(IReadOnlyList<ScaffoldDefinition> definitions)
    {
        var navigationLinks = string.Join(Environment.NewLine, definitions.Select(definition => $$"""
            <MudNavLink Href="/{{definition.Route}}" Match="NavLinkMatch.Prefix" Icon="@{{definition.NavigationIcon}}">
                {{definition.FeatureNamePlural}}
            </MudNavLink>
"""));

        return $$"""
@inherits LayoutComponentBase

<MudLayout>
    <MudDrawer Open="true" Elevation="1" Variant="DrawerVariant.Mini">
        <MudNavMenu>
            <MudNavLink Href="/" Match="NavLinkMatch.All" Icon="@Icons.Material.Filled.Home">
                Home
            </MudNavLink>
{{navigationLinks}}
        </MudNavMenu>
    </MudDrawer>

    <MudMainContent Class="pa-4">
        @ChildContent
    </MudMainContent>
</MudLayout>
""";
    }

    public static string RenderNavLayoutCodeBehind()
    {
        return """
using Microsoft.AspNetCore.Components;

namespace Itp.App.Web.Components.Layout;

public partial class NavLayout
{
    [Parameter]
    public RenderFragment? ChildContent { get; set; }
}
""";
    }

    public static string RenderMainLayout()
    {
        return """
@inherits LayoutComponentBase

<MudThemeProvider />
<MudPopoverProvider />
<MudDialogProvider />
<MudSnackbarProvider />

<NavLayout>
    @Body
</NavLayout>
""";
    }

    public static string RenderMainLayoutCodeBehind()
    {
        return """
using Microsoft.AspNetCore.Components;

namespace Itp.App.Web.Components.Layout;

public partial class MainLayout : LayoutComponentBase
{
}
""";
    }

    public static string RenderHomePage(IReadOnlyList<ScaffoldDefinition> definitions)
    {
        var featureCards = string.Join(Environment.NewLine, definitions.Select(definition => $$"""
    <MudItem xs="12" md="6" lg="4">
        <MudPaper Class="pa-4 h-100">
            <MudStack Spacing="2">
                <MudText Typo="Typo.h6">{{definition.FeatureNamePlural}}</MudText>
                <MudButton Href="/{{definition.Route}}" Variant="Variant.Filled" Color="Color.Primary">
                    Zur Übersicht
                </MudButton>
            </MudStack>
        </MudPaper>
    </MudItem>
"""));

        return $$"""
@page "/"

<PageTitle>Home</PageTitle>

<MudPaper Class="pa-6">
    <MudText Typo="Typo.h4">Generierte DB-Objekte</MudText>
    <MudText Typo="Typo.body1" Class="mt-2">Das Scaffold wurde fuer {{definitions.Count}} DB-Objekt(e) erzeugt.</MudText>
    <MudGrid Class="mt-4">
{{featureCards}}
    </MudGrid>
</MudPaper>
""";
    }

    public static string RenderErrorPage()
    {
        return """
@page "/error"

<PageTitle>Fehler</PageTitle>

<MudAlert Severity="Severity.Error" Variant="Variant.Filled">
    Beim Laden der Seite ist ein Fehler aufgetreten.
</MudAlert>
""";
    }

    public static string RenderPage(ScaffoldDefinition definition)
    {
        var titleColumns = string.Join(Environment.NewLine, definition.Fields.Where(field => field.List).Select(RenderPageColumn));

        var toolbar = new StringBuilder();
        foreach (var field in definition.Fields.Where(field => field.FilterMode == FilterMode.Lookup && field.ToolbarFilter && !string.IsNullOrWhiteSpace(field.LookupName)))
        {
            toolbar.AppendLine($$"""
        <MudSelect T="int?"
                   Value="_selected{{field.Name}}"
                   ValueChanged="On{{field.Name}}FilterChanged"
                   Label="{{field.Title ?? field.Name}}"
                   Margin="Margin.Dense"
                   Variant="Variant.Outlined"
                   Style="min-width: 240px;">
            <MudSelectItem T="int?" Value="@((int?)null)">- Alle -</MudSelectItem>
            @foreach (var item in _lookupOptions.{{field.LookupName}})
            {
                <MudSelectItem T="int?" Value="@((int?)item.Id)">@item.Text</MudSelectItem>
            }
        </MudSelect>
""");
        }

        return $$"""
@page "/{{definition.Route}}"

<PageTitle>{{definition.FeatureNamePlural}}</PageTitle>

<MudStack Row="true" Spacing="2" Class="mb-4">
    <MudText Typo="Typo.h4">{{definition.FeatureNamePlural}}</MudText>
    <MudSpacer />
    <MudButton Variant="Variant.Filled" Color="Color.Primary" OnClick="Create{{definition.FeatureNameSingular}}Async">
        Neuer {{definition.FeatureNameSingular}}
    </MudButton>
</MudStack>

<MudDataGrid T="{{definition.ModelClassName}}"
             @ref="_grid"
             Items="_items"
             Loading="_isLoading"
             ReadOnly="true"
             Dense="true"
             Hover="true"
             Filterable="true"
             FilterMode="DataGridFilterMode.ColumnFilterRow"
             QuickFilter="QuickFilter"
             SortMode="SortMode.Multiple">
    <ToolBarContent>
{{toolbar.ToString().TrimEnd()}}
        <MudSpacer />
        <MudButtonGroup Variant="Variant.Outlined" Color="Color.Primary">
            <MudButton Disabled="_isLoading || _isExporting" StartIcon="@Icons.Material.Outlined.TableView" OnClick="@(() => ExportAsync(GridExportFormat.Csv))">CSV</MudButton>
            <MudButton Disabled="_isLoading || _isExporting" StartIcon="@Icons.Material.Outlined.GridOn" OnClick="@(() => ExportAsync(GridExportFormat.Excel))">Excel</MudButton>
            <MudButton Disabled="_isLoading || _isExporting" StartIcon="@Icons.Material.Outlined.PictureAsPdf" OnClick="@(() => ExportAsync(GridExportFormat.Pdf))">PDF</MudButton>
        </MudButtonGroup>
        <MudTextField T="string"
                      @bind-Value="_searchText"
                      Placeholder="Suchen..."
                      Adornment="Adornment.Start"
                      AdornmentIcon="@Icons.Material.Outlined.Search"
                      Immediate="true"
                      DebounceInterval="200"
                      Margin="Margin.Dense"
                      Variant="Variant.Outlined"
                      Clearable="true" />
    </ToolBarContent>
    <Columns>
        <TemplateColumn Title="Aktionen" Sortable="false" Filterable="false" CellStyle="width:1%; white-space:nowrap;">
            <CellTemplate>
                <MudStack Row="true" Spacing="0" Wrap="Wrap.NoWrap" Class="justify-start">
                    <MudIconButton Icon="@Icons.Material.Filled.Edit" Color="Color.Primary" Size="Size.Small" OnClick="@(() => Edit{{definition.FeatureNameSingular}}Async(context.Item))" />
                    <MudIconButton Icon="@Icons.Material.Filled.Delete" Color="Color.Error" Size="Size.Small" OnClick="@(() => Delete{{definition.FeatureNameSingular}}Async(context.Item.{{definition.KeyPropertyName}}))" />
                </MudStack>
            </CellTemplate>
        </TemplateColumn>
{{titleColumns}}
    </Columns>
    <PagerContent>
        <MudDataGridPager T="{{definition.ModelClassName}}" />
    </PagerContent>
</MudDataGrid>
""";
    }

    public static string RenderPageCodeBehind(ScaffoldDefinition definition)
    {
        var lookupOptionsInitialization = definition.Lookups.Count > 0
            ? $$"""
    private {{definition.LookupOptionsClassName}} _lookupOptions = new();
"""
            : string.Empty;
        var onInitialized = definition.Lookups.Count > 0
            ? $$"""
    protected override async Task OnInitializedAsync()
    {
        _lookupOptions = await {{definition.ServiceClassName}}.GetLookupOptionsAsync();
        await LoadAsync();
    }
"""
            : """
    protected override async Task OnInitializedAsync()
    {
        await LoadAsync();
    }
""";

        var filterFields = new StringBuilder();
        foreach (var field in definition.Fields.Where(field => field.FilterMode != FilterMode.None))
        {
            filterFields.AppendLine(field.FilterMode == FilterMode.Lookup
                ? $"    private int? _selected{field.Name};"
                : $"    private string _{ToCamelCase(field.Name)}Filter = string.Empty;");
        }

        var createAssignments = string.Join(Environment.NewLine, definition.Fields.Where(field => field.IsEditField && field.DefaultValue is not null).Select(field => $"            {field.Name} = {field.DefaultValue},"));
        if (string.IsNullOrWhiteSpace(createAssignments))
        {
            createAssignments = "            // Standardwerte bei Bedarf ergaenzen.";
        }

        var quickSearchTerms = string.Join(Environment.NewLine, definition.Fields.Where(field => field.List && field.FilterMode != FilterMode.Lookup).Select(field => $"            || Contains({RenderSearchExpression(field)}, _searchText)"));
        var extraFilters = string.Join(Environment.NewLine, definition.Fields.Where(field => field.FilterMode != FilterMode.None).Select(RenderFilterClause));
        var onFilterChanged = string.Join(Environment.NewLine, definition.Fields.Where(field => field.FilterMode != FilterMode.None).Select(RenderFilterHandler));
        var exportColumns = string.Join(Environment.NewLine, definition.Fields.Where(field => field.List).Select(RenderExportColumn));
        var lookupHelpers = string.Join(Environment.NewLine, definition.Lookups.Select(lookup => $$"""
    private string Get{{lookup.Name}}Text(int? value)
    {
        if (!value.HasValue)
        {
            return string.Empty;
        }

        var item = _lookupOptions.{{lookup.Name}}.FirstOrDefault(x => x.Id == value.Value);
        return item?.Text ?? string.Empty;
    }
"""));
        var cloneMethod = $$"""
    private static {{definition.ModelClassName}} CloneModel({{definition.ModelClassName}} model)
        => new()
        {
{{string.Join(Environment.NewLine, definition.Fields.Where(field => field.InModel).Select(field => $"            {field.Name} = model.{field.Name},"))}}
        };
""";

        return $$"""
using Itp.App.Bll.Interfaces;
using Itp.App.Bll.Models;
using Itp.App.Web.Services;
using Microsoft.AspNetCore.Components;
using MudBlazor;

namespace Itp.App.Web.Components.Pages;

public partial class {{definition.PageClassName}}
{
    [Inject] public required {{definition.ServiceInterfaceName}} {{definition.ServiceClassName}} { get; set; }
    [Inject] public required IDialogService DialogService { get; set; }
    [Inject] public required ISnackbar Snackbar { get; set; }
    [Inject] public required ILogger<{{definition.PageClassName}}> Logger { get; set; }
    [Inject] public required IGridExportService GridExportService { get; set; }
    [Inject] public required IFileDownloadService FileDownloadService { get; set; }

    private List<{{definition.ModelClassName}}> _items = [];
{{lookupOptionsInitialization}}    private MudDataGrid<{{definition.ModelClassName}}>? _grid;
    private bool _isLoading;
    private bool _isExporting;
    private string _searchText = string.Empty;
{{filterFields.ToString().TrimEnd()}}

{{onInitialized}}
    private async Task LoadAsync()
    {
        try
        {
            _isLoading = true;
            _items = (await {{definition.ServiceClassName}}.Get{{definition.FeatureNamePlural}}Async()).ToList();
        }
        catch (Exception ex)
        {
            Logger.LogError(ex, "{{definition.FeatureNamePlural}} konnten nicht geladen werden.");
            Snackbar.Add("{{definition.FeatureNamePlural}} konnten nicht geladen werden.", Severity.Error);
        }
        finally
        {
            _isLoading = false;
        }
    }

    private async Task Create{{definition.FeatureNameSingular}}Async()
    {
        await ShowEditDialogAsync(new {{definition.ModelClassName}}
        {
{{createAssignments}}
        });
    }

    private async Task Edit{{definition.FeatureNameSingular}}Async({{definition.ModelClassName}} model)
    {
        await ShowEditDialogAsync(CloneModel(model));
    }

    private async Task ShowEditDialogAsync({{definition.ModelClassName}} model)
    {
        var parameters = new DialogParameters<{{definition.EditDialogClassName}}> { { x => x.Model, model } };
        var dialog = await DialogService.ShowAsync<{{definition.EditDialogClassName}}>(
            {{RenderIsNewKeyExpression("model." + definition.KeyPropertyName, definition)}} ? "Neuer {{definition.FeatureNameSingular}}" : "{{definition.FeatureNameSingular}} bearbeiten",
            parameters,
            new DialogOptions { MaxWidth = MaxWidth.Large, FullWidth = true, CloseOnEscapeKey = true });

        var result = await dialog.Result;
        if (result is { Canceled: false })
        {
            await LoadAsync();
            Snackbar.Add("{{definition.FeatureNameSingular}} gespeichert.", Severity.Success);
        }
    }

    private async Task Delete{{definition.FeatureNameSingular}}Async({{RenderKeyParameterType(definition)}} id)
    {
        try
        {
            await {{definition.ServiceClassName}}.Delete{{definition.FeatureNameSingular}}Async(id);
            await LoadAsync();
            Snackbar.Add("{{definition.FeatureNameSingular}} geloescht.", Severity.Success);
        }
        catch (Exception ex)
        {
            Logger.LogError(ex, "{{definition.FeatureNameSingular}} konnte nicht geloescht werden.");
            Snackbar.Add("{{definition.FeatureNameSingular}} konnte nicht geloescht werden.", Severity.Error);
        }
    }

    private async Task ExportAsync(GridExportFormat format)
    {
        try
        {
            _isExporting = true;
            var exportItems = GetExportItems();
            if (exportItems.Count == 0)
            {
                Snackbar.Add("Es sind keine Daten fuer den Export vorhanden.", Severity.Warning);
                return;
            }

            var request = new GridExportRequest<{{definition.ModelClassName}}>
            {
                BaseFileName = "{{definition.Route}}",
                Title = "{{definition.FeatureNamePlural}}",
                WorksheetName = "{{definition.FeatureNamePlural}}",
                Columns = GetExportColumns(),
                Items = exportItems
            };

            var document = GridExportService.Export(request, format);
            await FileDownloadService.DownloadAsync(document);
            Snackbar.Add($"Export nach {GetExportLabel(format)} erstellt.", Severity.Success);
        }
        catch (Exception ex)
        {
            Logger.LogError(ex, "Export der {{definition.FeatureNamePlural}} nach {Format} ist fehlgeschlagen.", format);
            Snackbar.Add($"Export nach {GetExportLabel(format)} ist fehlgeschlagen.", Severity.Error);
        }
        finally
        {
            _isExporting = false;
        }
    }

    private bool QuickFilter({{definition.ModelClassName}} model)
    {
        var matchesQuickSearch =
            string.IsNullOrWhiteSpace(_searchText)
{{quickSearchTerms}};

        return matchesQuickSearch
{{extraFilters}};
    }

{{onFilterChanged}}
    private IReadOnlyList<{{definition.ModelClassName}}> GetExportItems()
    {
        var filteredItems = (_grid?.FilteredItems ?? _items).ToList();
        return ApplySortDefinitions(filteredItems).ToList();
    }

    private IEnumerable<{{definition.ModelClassName}}> ApplySortDefinitions(IEnumerable<{{definition.ModelClassName}}> source)
    {
        if (_grid?.SortDefinitions is null || _grid.SortDefinitions.Count == 0)
        {
            return source;
        }

        IOrderedEnumerable<{{definition.ModelClassName}}>? orderedItems = null;
        foreach (var definition in _grid.SortDefinitions.Values.OrderBy(definition => definition.Index))
        {
            orderedItems = orderedItems is null
                ? ApplyInitialSort(source, definition)
                : ApplyThenSort(orderedItems, definition);
        }

        return orderedItems ?? source;
    }

    private static IOrderedEnumerable<{{definition.ModelClassName}}> ApplyInitialSort(IEnumerable<{{definition.ModelClassName}}> source, SortDefinition<{{definition.ModelClassName}}> definition)
        => definition.Descending ? source.OrderByDescending(definition.SortFunc, CreateComparer(definition)) : source.OrderBy(definition.SortFunc, CreateComparer(definition));

    private static IOrderedEnumerable<{{definition.ModelClassName}}> ApplyThenSort(IOrderedEnumerable<{{definition.ModelClassName}}> source, SortDefinition<{{definition.ModelClassName}}> definition)
        => definition.Descending ? source.ThenByDescending(definition.SortFunc, CreateComparer(definition)) : source.ThenBy(definition.SortFunc, CreateComparer(definition));

    private static IComparer<object?> CreateComparer(SortDefinition<{{definition.ModelClassName}}> definition)
    {
        if (definition.Comparer is IComparer<object?> comparer)
        {
            return Comparer<object?>.Create((left, right) => comparer.Compare(left, right));
        }

        if (definition.Comparer is IComparer<object> nonNullableComparer)
        {
            return Comparer<object?>.Create((left, right) => nonNullableComparer.Compare(left!, right!));
        }

        return Comparer<object?>.Create(CompareObjects);
    }

    private static int CompareObjects(object? left, object? right)
    {
        if (ReferenceEquals(left, right)) return 0;
        if (left is null) return -1;
        if (right is null) return 1;
        if (left is IComparable comparable) return comparable.CompareTo(right);
        return StringComparer.OrdinalIgnoreCase.Compare(left.ToString(), right.ToString());
    }

    private IReadOnlyList<GridExportColumnDefinition<{{definition.ModelClassName}}>> GetExportColumns()
        =>
        [
{{exportColumns}}
        ];

{{lookupHelpers}}
{{cloneMethod}}
    private static string FormatDate(DateTime? value) => value?.ToString("dd.MM.yyyy") ?? string.Empty;
    private static string GetExportLabel(GridExportFormat format) => format switch { GridExportFormat.Csv => "CSV", GridExportFormat.Excel => "Excel", GridExportFormat.Pdf => "PDF", _ => format.ToString() };
    private static string GetObjektstatusColorStyle(string? color)
    {
        const string baseStyle = "display:inline-block;width:12px;height:12px;border-radius:2px;border:1px solid var(--mud-palette-lines-default);";
        return string.IsNullOrWhiteSpace(color) ? $"{baseStyle}background-color:transparent;" : $"{baseStyle}background-color:{color};";
    }
    private static bool Contains(string? source, string? value) => !string.IsNullOrWhiteSpace(source) && !string.IsNullOrWhiteSpace(value) && source.Contains(value.Trim(), StringComparison.OrdinalIgnoreCase);
}
""";
    }

    public static string RenderDialog(ScaffoldDefinition definition)
    {
        var controls = string.Join(Environment.NewLine, definition.Fields.Where(field => field.IsEditField).Select(RenderDialogField));
        return $$"""
<MudDialog>
    <DialogContent>
        <MudForm @ref="_form">
            <MudGrid>
{{controls}}
            </MudGrid>
        </MudForm>
    </DialogContent>
    <DialogActions>
        <MudButton Variant="Variant.Text" OnClick="Cancel">Abbrechen</MudButton>
        <MudButton Variant="Variant.Filled" Color="Color.Primary" OnClick="SaveAsync">Speichern</MudButton>
    </DialogActions>
</MudDialog>
""";
    }

    public static string RenderDialogCodeBehind(ScaffoldDefinition definition)
    {
        var lookupState = definition.Lookups.Count > 0 ? $"    private {definition.LookupOptionsClassName} _lookupOptions = new();\n" : string.Empty;
        var lookupLoad = definition.Lookups.Count > 0 ? $"        _lookupOptions = await {definition.ServiceClassName}.GetLookupOptionsAsync();\n" : string.Empty;

        var lookupHelpers = string.Join(Environment.NewLine, definition.Lookups.Select(lookup => $$"""
    private string Get{{lookup.Name}}Text(int? value)
    {
        if (!value.HasValue)
        {
            return EmptySelectionText;
        }

        var item = _lookupOptions.{{lookup.Name}}.FirstOrDefault(x => x.Id == value);
        return item?.Text ?? EmptySelectionText;
    }
"""));

        var selectedProperties = string.Join(Environment.NewLine, definition.Fields.Where(field => field.IsEditField && field.Editor == EditorKind.Lookup).Select(field => $$"""
    private int? Selected{{field.Name}}
    {
        get => Model.{{field.Name}} == 0 ? null : Model.{{field.Name}};
        set => Model.{{field.Name}} = value.GetValueOrDefault();
    }
"""));

        return $$"""
using Itp.App.Bll.Interfaces;
using Itp.App.Bll.Models;
using Microsoft.AspNetCore.Components;
using MudBlazor;

namespace Itp.App.Web.Components.Pages;

public partial class {{definition.EditDialogClassName}}
{
    [CascadingParameter] private IMudDialogInstance MudDialog { get; set; } = default!;
    [Parameter] public {{definition.ModelClassName}} Model { get; set; } = new();
    [Inject] public required {{definition.ServiceInterfaceName}} {{definition.ServiceClassName}} { get; set; }

    private MudForm? _form;
{{lookupState}}    private const string EmptySelectionText = "- Alle -";

    protected override async Task OnInitializedAsync()
    {
{{lookupLoad}}    }

{{selectedProperties}}
{{lookupHelpers}}
    private async Task SaveAsync()
    {
        if (_form is not null)
        {
            await _form.Validate();
            if (!_form.IsValid)
            {
                return;
            }
        }

        await {{definition.ServiceClassName}}.Save{{definition.FeatureNameSingular}}Async(Model);
        MudDialog.Close(DialogResult.Ok(Model));
    }

    private void Cancel() => MudDialog.Cancel();
}
""";
    }

    public static string RenderIntegrationNotes(IReadOnlyList<ScaffoldDefinition> definitions, IReadOnlyList<LookupDefinition> lookupEntities)
    {
        var lookupDbSets = string.Join(Environment.NewLine, lookupEntities
            .DistinctBy(lookup => lookup.EntityClassName)
            .Select(lookup => $"public virtual DbSet<{lookup.EntityClassName}> {lookup.EntityClassName}Lookup {{ get; set; }}"));

        var dbSets = string.Join(Environment.NewLine, definitions
            .Select(definition => $"public virtual DbSet<{definition.EntityClassName}> {definition.FeatureNamePlural} {{ get; set; }}")
            .Distinct(StringComparer.Ordinal));
        var viewDbSets = string.Join(Environment.NewLine, definitions
            .Where(definition => !string.IsNullOrWhiteSpace(definition.ViewClassName))
            .Select(definition => $"public virtual DbSet<{definition.ViewClassName}> {definition.FeatureNamePlural}View {{ get; set; }}")
            .Distinct(StringComparer.Ordinal));
        var serviceRegistrations = string.Join(Environment.NewLine, definitions.Select(definition =>
            $"builder.Services.AddScoped<{definition.ServiceInterfaceName}, {definition.ServiceClassName}>();"));
        var pageList = string.Join(Environment.NewLine, definitions.Select(definition => $"- `{definition.PageClassName}.razor` unter Route `/{definition.Route}`"));

        return $$"""
# Integration fuer mehrere DB-Objekte

## App-Projekt
- Das lauffaehige Blazor-Projekt liegt unter `App/Itp.App.Web.csproj`.

## AppDbContext
{{dbSets}}
{{viewDbSets}}
{{lookupDbSets}}

## Program.cs
{{serviceRegistrations}}

## Layout und Pages
- Die Scaffold-Struktur liegt innerhalb von `App/` unter `Bll/`, `Dal/`, `Web/` und `Components/`.
- Das Startprojekt ist bereits erzeugt; Layouts und Pages sind direkt im App-Projekt eingebunden.
{{pageList}}

## Hinweise
- Die erzeugten Dateien sind ein Scaffold und muessen gegen die Live-DB sowie gegen konkrete Lookup- und Validierungsregeln verifiziert werden.
- Lookup-Selects werden nur fuer FK-Felder erzeugt, deren Zieltabelle genau eine geeignete Textspalte besitzt.
""";
    }

    private static string RenderLoadExpression(FieldDefinition field)
    {
        if (string.IsNullOrWhiteSpace(field.Template))
        {
            return $"row.{field.Name}";
        }

        var placeholders = TemplatePlaceholderRegex()
            .Matches(field.Template)
            .Select(match => match.Groups[1].Value)
            .Distinct(StringComparer.Ordinal)
            .ToList();

        var dictionary = string.Join(", ", placeholders.Select(name => $"[\"{name}\"] = row.{name}?.ToString()"));
        return $"BuildTemplate(\"{field.Template}\", new Dictionary<string, string?> {{ {dictionary} }})";
    }

    private static string RenderSaveExpression(FieldDefinition field)
    {
        if (!field.IsString)
        {
            return $"model.{field.Name}";
        }

        if (field.Required)
        {
            return $"NormalizeRequiredText(model.{field.Name}, nameof(model.{field.Name}), {field.MaxLength?.ToString() ?? "null"})";
        }

        return $"NormalizeText(model.{field.Name})";
    }

    private static string RenderKeyParameterType(ScaffoldDefinition definition)
        => definition.Fields.First(field => field.Name.Equals(definition.KeyPropertyName, StringComparison.Ordinal)).ClrType;

    private static string RenderIsNewKeyExpression(string keyExpression, ScaffoldDefinition definition)
    {
        var keyField = definition.Fields.First(field => field.Name.Equals(definition.KeyPropertyName, StringComparison.Ordinal));
        return keyField.ClrType switch
        {
            "string" or "string?" => $"string.IsNullOrWhiteSpace({keyExpression})",
            "int" or "int?" => $"{keyExpression} <= 0",
            "long" or "long?" => $"{keyExpression} <= 0",
            "short" or "short?" => $"{keyExpression} <= 0",
            "decimal" or "decimal?" => $"{keyExpression} <= 0",
            _ when keyField.IsNullableValueType => $"!{keyExpression}.HasValue",
            _ => "false"
        };
    }

    private static string RenderPageColumn(FieldDefinition field)
    {
        var property = $"x => x.{field.Name}";
        var title = field.Title ?? field.Name;
        var format = string.IsNullOrWhiteSpace(field.Format) ? string.Empty : $" Format=\"{field.Format}\"";

        if (field.FilterMode == FilterMode.Lookup && !string.IsNullOrWhiteSpace(field.LookupName))
        {
            return $$"""
        <PropertyColumn Property="{{property}}" Title="{{title}}"{{format}}>
            <FilterTemplate>
                <MudSelect T="int?" Value="_selected{{field.Name}}" ValueChanged="On{{field.Name}}FilterChanged" Margin="Margin.Dense">
                    <MudSelectItem T="int?" Value="@((int?)null)">- Alle -</MudSelectItem>
                    @foreach (var item in _lookupOptions.{{field.LookupName}})
                    {
                        <MudSelectItem T="int?" Value="@((int?)item.Id)">@item.Text</MudSelectItem>
                    }
                </MudSelect>
            </FilterTemplate>
            <CellTemplate>
                <span>@Get{{field.LookupName}}Text(context.Item.{{field.Name}})</span>
            </CellTemplate>
        </PropertyColumn>
""";
        }

        if (field.IsStatusField)
        {
            return $$"""
        <PropertyColumn Property="{{property}}" Title="{{title}}"{{format}}>
            <FilterTemplate>
                <MudTextField T="string" Value="_{{ToCamelCase(field.Name)}}Filter" ValueChanged="On{{field.Name}}FilterChanged" Immediate="true" DebounceInterval="200" Clearable="true" Margin="Margin.Dense" />
            </FilterTemplate>
            <CellTemplate>
                <MudStack Row="true" AlignItems="AlignItems.Center" Spacing="1">
                    <span style="@GetObjektstatusColorStyle(context.Item.ObjektstatusFarbe)"></span>
                    <span>@context.Item.{{field.Name}}</span>
                </MudStack>
            </CellTemplate>
        </PropertyColumn>
""";
        }

        return field.FilterMode == FilterMode.Text
            ? $$"""
        <PropertyColumn Property="{{property}}" Title="{{title}}"{{format}}>
            <FilterTemplate>
                <MudTextField T="string" Value="_{{ToCamelCase(field.Name)}}Filter" ValueChanged="On{{field.Name}}FilterChanged" Immediate="true" DebounceInterval="200" Clearable="true" Margin="Margin.Dense" />
            </FilterTemplate>
        </PropertyColumn>
"""
            : $$"""
        <PropertyColumn Property="{{property}}" Title="{{title}}"{{format}} />
""";
    }

    private static string RenderDialogField(FieldDefinition field)
    {
        var label = field.Title ?? field.Name;
        var required = field.Required ? " Required=\"true\"" : string.Empty;
        var maxLength = field.MaxLength.HasValue ? $" MaxLength=\"{field.MaxLength.Value}\"" : string.Empty;
        var disabled = field.ReadOnly ? " Disabled=\"true\"" : string.Empty;
        var binding = field.Editor == EditorKind.Lookup ? $"@bind-Value=\"Selected{field.Name}\"" : $"@bind-Value=\"Model.{field.Name}\"";

        return field.Editor switch
        {
            EditorKind.Date => $$"""
                <MudItem xs="12" sm="6">
                    <MudDatePicker @bind-Date="Model.{{field.Name}}" Label="{{label}}"{{required}}{{disabled}} />
                </MudItem>
""",
            EditorKind.Lookup => $$"""
                <MudItem xs="12" sm="6">
                    <MudSelect T="int?" {{binding}} Label="{{label}}"{{required}} ToStringFunc="Get{{field.LookupName}}Text">
                        <MudSelectItem T="int?" Value="@((int?)null)">- Alle -</MudSelectItem>
                        @foreach (var item in _lookupOptions.{{field.LookupName}})
                        {
                            <MudSelectItem T="int?" Value="@((int?)item.Id)">@item.Text</MudSelectItem>
                        }
                    </MudSelect>
                </MudItem>
""",
            _ => $$"""
                <MudItem xs="12" sm="6">
                    <MudTextField {{binding}} Label="{{label}}"{{required}}{{maxLength}}{{disabled}} />
                </MudItem>
"""
        };
    }

    private static string RenderLookupMethod(ScaffoldDefinition definition)
    {
        var lookups = new StringBuilder();
        foreach (var lookup in definition.Lookups)
        {
            var orderBy = lookup.OrderBy.Count == 0
                ? string.Empty
                : string.Join(Environment.NewLine, lookup.OrderBy.Select((field, index) => index == 0
                    ? $"            .OrderBy(x => x.{field})"
                    : $"            .ThenBy(x => x.{field})"));

            lookups.AppendLine($$"""
        var {{ToCamelCase(lookup.Name)}}Rows = await context.Set<{{lookup.EntityClassName}}>()
{{orderBy}}
            .ToListAsync(cancellationToken);
        var {{ToCamelCase(lookup.Name)}} = {{ToCamelCase(lookup.Name)}}Rows
            .Select(x => new LookupItemModel
            {
                Id = x.{{lookup.IdPropertyName}},
                Text = x.{{lookup.TextPropertyName}} ?? string.Empty
            })
            .Where(x => !string.IsNullOrWhiteSpace(x.Text))
            .ToList();

""");
        }

        var assignments = string.Join("," + Environment.NewLine, definition.Lookups.Select(lookup => $"            {lookup.Name} = {ToCamelCase(lookup.Name)}"));

        return $$"""
    public async Task<{{definition.LookupOptionsClassName}}> GetLookupOptionsAsync(CancellationToken cancellationToken = default)
    {
{{lookups.ToString().TrimEnd()}}
        return new {{definition.LookupOptionsClassName}}
        {
{{assignments}}
        };
    }

""";
    }

    private static string RenderFilterClause(FieldDefinition field)
        => field.FilterMode == FilterMode.Lookup
            ? $"            && (!_selected{field.Name}.HasValue || model.{field.FilterPropertyName ?? field.Name} == _selected{field.Name}.Value)"
            : $"            && (string.IsNullOrWhiteSpace(_{ToCamelCase(field.Name)}Filter) || Contains({RenderSearchExpression(field)}, _{ToCamelCase(field.Name)}Filter))";

    private static string RenderFilterHandler(FieldDefinition field)
        => field.FilterMode == FilterMode.Lookup
            ? $"    private void On{field.Name}FilterChanged(int? value) => _selected{field.Name} = value;"
            : $"    private void On{field.Name}FilterChanged(string? value) => _{ToCamelCase(field.Name)}Filter = value ?? string.Empty;";

    private static string RenderExportColumn(FieldDefinition field)
    {
        var valueSelector = field.ClrType switch
        {
            _ when field.FilterMode == FilterMode.Lookup && !string.IsNullOrWhiteSpace(field.LookupName) => $"Get{field.LookupName}Text(item.{field.Name})",
            "DateTime?" or "DateTime" => $"FormatDate(item.{field.Name})",
            _ when field.IsStatusField => $"item.{field.Name} ?? string.Empty",
            _ when field.IsNullableValueType => $"item.{field.Name}?.ToString() ?? string.Empty",
            _ => field.IsString ? $"item.{field.Name} ?? string.Empty" : $"item.{field.Name}.ToString()"
        };

        return $"            new() {{ Header = \"{field.Title ?? field.Name}\", WidthWeight = 1, ValueSelector = item => {valueSelector} }},";
    }

    private static string RenderPropertyConfiguration(FieldDefinition field, bool useView)
    {
        var builder = new StringBuilder($"builder.Property(x => x.{field.Name}).HasColumnName(\"{field.ColumnName}\")");

        if (field.Precision.HasValue)
        {
            builder.Append($".HasPrecision({field.Precision.Value})");
        }

        if (!string.IsNullOrWhiteSpace(field.ColumnType))
        {
            builder.Append($".HasColumnType(\"{field.ColumnType}\")");
        }

        if (field.MaxLength.HasValue)
        {
            builder.Append($".HasMaxLength({field.MaxLength.Value})");
        }

        if (field.Required)
        {
            builder.Append(".IsRequired()");
        }

        if (!useView && field.IsKey)
        {
            builder.Append(".ValueGeneratedOnAdd()");
        }

        builder.Append(';');
        return builder.ToString();
    }

    private static string RenderProperties(IEnumerable<FieldDefinition> fields, int indentation)
        => string.Join(Environment.NewLine, fields.Select(field => $"{new string(' ', indentation)}public {field.ClrType} {field.Name} {{ get; set; }}{field.PropertyInitializer}"));

    private static string RenderSearchExpression(FieldDefinition field)
        => field.ClrType switch
        {
            "DateTime?" or "DateTime" => $"model.{field.Name}?.ToString(\"dd.MM.yyyy\")",
            _ when field.IsNullableValueType => $"model.{field.Name}?.ToString()",
            _ when field.IsValueType => $"model.{field.Name}.ToString()",
            _ => $"model.{field.Name}"
        };

    private static string ToCamelCase(string value) => string.IsNullOrWhiteSpace(value) ? string.Empty : char.ToLowerInvariant(value[0]) + value[1..];

    private static string BuildUniqueMemberName(string baseName, HashSet<string> usedNames)
    {
        var candidate = string.IsNullOrWhiteSpace(baseName) ? "Wert" : baseName;
        if (!usedNames.Contains(candidate))
        {
            usedNames.Add(candidate);
            return candidate;
        }

        var suffix = 2;
        while (usedNames.Contains(candidate + suffix.ToString(CultureInfo.InvariantCulture)))
        {
            suffix++;
        }

        var uniqueName = candidate + suffix.ToString(CultureInfo.InvariantCulture);
        usedNames.Add(uniqueName);
        return uniqueName;
    }

    [GeneratedRegex("{([^}]+)}", RegexOptions.CultureInvariant)]
    private static partial Regex TemplatePlaceholderRegex();
}

internal sealed record ScaffoldDefinition
{
    [JsonPropertyName("sourceObjectName")]
    public string SourceObjectName { get; init; } = string.Empty;

    [JsonPropertyName("sourceObjectType")]
    public DbObjectType SourceObjectType { get; init; }

    [JsonPropertyName("featureNameSingular")]
    public string FeatureNameSingular { get; init; } = string.Empty;

    [JsonPropertyName("featureNamePlural")]
    public string FeatureNamePlural { get; init; } = string.Empty;

    [JsonPropertyName("route")]
    public string Route { get; init; } = string.Empty;

    [JsonPropertyName("tableName")]
    public string TableName { get; init; } = string.Empty;

    [JsonPropertyName("entityClassName")]
    public string EntityClassName { get; init; } = string.Empty;

    [JsonPropertyName("viewName")]
    public string ViewName { get; init; } = string.Empty;

    [JsonPropertyName("viewClassName")]
    public string ViewClassName { get; init; } = string.Empty;

    [JsonPropertyName("usesGeneratedViewQuery")]
    public bool UsesGeneratedViewQuery { get; init; }

    [JsonPropertyName("keyPropertyName")]
    public string KeyPropertyName { get; init; } = string.Empty;

    [JsonPropertyName("serviceInterfaceName")]
    public string ServiceInterfaceName { get; init; } = string.Empty;

    [JsonPropertyName("serviceClassName")]
    public string ServiceClassName { get; init; } = string.Empty;

    [JsonPropertyName("modelClassName")]
    public string ModelClassName { get; init; } = string.Empty;

    [JsonPropertyName("lookupOptionsClassName")]
    public string LookupOptionsClassName { get; init; } = string.Empty;

    [JsonPropertyName("pageClassName")]
    public string PageClassName { get; init; } = string.Empty;

    [JsonPropertyName("editDialogClassName")]
    public string EditDialogClassName { get; init; } = string.Empty;

    [JsonPropertyName("navigationIcon")]
    public string NavigationIcon { get; init; } = "Icons.Material.Filled.Extension";

    [JsonPropertyName("fields")]
    public List<FieldDefinition> Fields { get; init; } = [];

    [JsonPropertyName("lookups")]
    public List<LookupDefinition> Lookups { get; init; } = [];
}

internal sealed record FieldDefinition
{
    [JsonPropertyName("name")]
    public string Name { get; init; } = string.Empty;

    [JsonPropertyName("clrType")]
    public string ClrType { get; init; } = "string?";

    [JsonPropertyName("columnName")]
    public string ColumnName { get; init; } = string.Empty;

    [JsonPropertyName("title")]
    public string? Title { get; init; }

    [JsonPropertyName("inEntity")]
    public bool InEntity { get; init; } = true;

    [JsonPropertyName("inView")]
    public bool InView { get; init; } = true;

    [JsonPropertyName("inModel")]
    public bool InModel { get; init; } = true;

    [JsonPropertyName("list")]
    public bool List { get; init; }

    [JsonPropertyName("edit")]
    public bool Edit { get; init; }

    [JsonPropertyName("load")]
    public bool Load { get; init; } = true;

    [JsonPropertyName("save")]
    public bool Save { get; init; } = true;

    [JsonPropertyName("required")]
    public bool Required { get; init; }

    [JsonPropertyName("maxLength")]
    public int? MaxLength { get; init; }

    [JsonPropertyName("precision")]
    public int? Precision { get; init; }

    [JsonPropertyName("columnType")]
    public string? ColumnType { get; init; }

    [JsonPropertyName("format")]
    public string? Format { get; init; }

    [JsonPropertyName("template")]
    public string? Template { get; init; }

    [JsonPropertyName("lookupName")]
    public string? LookupName { get; init; }

    [JsonPropertyName("filterMode")]
    public FilterMode FilterMode { get; init; }

    [JsonPropertyName("filterPropertyName")]
    public string? FilterPropertyName { get; init; }

    [JsonPropertyName("toolbarFilter")]
    public bool ToolbarFilter { get; init; }

    [JsonPropertyName("editor")]
    public EditorKind Editor { get; init; } = EditorKind.Text;

    [JsonPropertyName("defaultValue")]
    public string? DefaultValue { get; init; }

    [JsonPropertyName("readOnly")]
    public bool ReadOnly { get; init; }

    [JsonPropertyName("statusField")]
    public bool IsStatusField { get; init; }

    [JsonPropertyName("key")]
    public bool IsKey { get; init; }

    [JsonIgnore]
    public bool IsEditField => Edit;

    [JsonIgnore]
    public bool IsString => ClrType.StartsWith("string", StringComparison.Ordinal);

    [JsonIgnore]
    public bool IsValueType => !IsString && !ClrType.EndsWith("?", StringComparison.Ordinal);

    [JsonIgnore]
    public bool IsNullableValueType => !IsString && ClrType.EndsWith("?", StringComparison.Ordinal);

    [JsonIgnore]
    public string PropertyInitializer => IsString && !ClrType.EndsWith("?", StringComparison.Ordinal) ? " = string.Empty;" : string.Empty;
}

internal sealed record LookupDefinition
{
    [JsonPropertyName("name")]
    public string Name { get; init; } = string.Empty;

    [JsonPropertyName("foreignKeyColumnName")]
    public string ForeignKeyColumnName { get; init; } = string.Empty;

    [JsonPropertyName("entityClassName")]
    public string EntityClassName { get; init; } = string.Empty;

    [JsonPropertyName("tableName")]
    public string TableName { get; init; } = string.Empty;

    [JsonPropertyName("idPropertyName")]
    public string IdPropertyName { get; init; } = string.Empty;

    [JsonPropertyName("referencedColumnName")]
    public string ReferencedColumnName { get; init; } = string.Empty;

    [JsonPropertyName("textPropertyName")]
    public string TextPropertyName { get; init; } = string.Empty;

    [JsonPropertyName("textColumnName")]
    public string TextColumnName { get; init; } = string.Empty;

    [JsonPropertyName("displayPropertyName")]
    public string DisplayPropertyName { get; init; } = string.Empty;

    [JsonPropertyName("orderBy")]
    public List<string> OrderBy { get; init; } = [];
}

internal enum FilterMode
{
    None,
    Text,
    Lookup
}

internal enum EditorKind
{
    Text,
    Date,
    Lookup
}

internal static class JsonOptions
{
    public static readonly JsonSerializerOptions Default = new()
    {
        AllowTrailingCommas = true,
        Converters = { new JsonStringEnumConverter() },
        PropertyNameCaseInsensitive = true,
        ReadCommentHandling = JsonCommentHandling.Skip
    };

    public static readonly JsonSerializerOptions Indented = new(Default)
    {
        WriteIndented = true
    };
}
