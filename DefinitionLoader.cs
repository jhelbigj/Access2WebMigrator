using System.Text.RegularExpressions;

internal static class DefinitionLoader
{
    public static Action<string>? ObjectProgressReporter { get; set; }

    public static async Task<LoadedDefinitions> LoadAsync(CommandArguments arguments)
    {
        var dbContext = await DbContextSettings.LoadAsync();
        var dbObjectNames = await ResolveDbObjectNamesAsync(dbContext);
        var definitions = new List<ScaffoldDefinition>();
        var logEntries = new List<string>();
        string? singleOutputFolderName = null;

        AppLog.Info($"DB-Objekte fuer Lauf: {string.Join(", ", dbObjectNames)}");

        foreach (var dbObjectName in dbObjectNames)
        {
            ObjectProgressReporter?.Invoke(dbObjectName);
            AppLog.Info($"Verarbeite DB-Objekt: {dbObjectName}");
            try
            {
                var metadata = await DbObjectMetadataReader.ReadAsync(dbObjectName, dbContext);
                var buildResult = DbObjectDefinitionFactory.Create(metadata);
                definitions.Add(buildResult.Definition);
                logEntries.Add($"[DB-Objekt] {metadata.ObjectName}");
                logEntries.AddRange(buildResult.LogEntries);

                if (singleOutputFolderName is null)
                {
                    singleOutputFolderName = metadata.ObjectName;
                }

                AppLog.Info($"DB-Objekt erfolgreich aufgebaut: {metadata.ObjectName}");
            }
            catch (Exception exception)
            {
                if (IsMissingPrimaryKeyError(exception))
                {
                    var skipMessage = $"[SKIP] {dbObjectName}: kein Primaerschluessel erkannt, Objekt wird uebersprungen.";
                    AppLog.Info(skipMessage);
                    logEntries.Add(skipMessage);
                    continue;
                }

                if (IsObjectNotFoundError(exception))
                {
                    var skipMessage = $"[SKIP] {dbObjectName}: Objekt im Zielkatalog nicht als Tabelle/View aufloesbar, wird uebersprungen.";
                    AppLog.Info(skipMessage);
                    logEntries.Add(skipMessage);
                    continue;
                }

                if (IsNotTableOrViewError(exception))
                {
                    var skipMessage = $"[SKIP] {dbObjectName}: kein TABLE/VIEW, wird ignoriert.";
                    AppLog.Info(skipMessage);
                    logEntries.Add(skipMessage);
                    continue;
                }

                AppLog.Error($"Fehler beim Verarbeiten von DB-Objekt {dbObjectName}.", exception);
                throw;
            }
        }

        if (definitions.Count == 0)
        {
            throw new InvalidOperationException("Keine verarbeitbaren DB-Objekte gefunden. Alle Objekte wurden verworfen oder uebersprungen.");
        }

        AppLog.Info("Pruefe Definitionen auf Kollisionen.");
        definitions = ResolveDefinitionCollisions(definitions);
        ValidateDefinitions(definitions);
        AppLog.Info("Kollisionspruefung erfolgreich.");

        return new LoadedDefinitions(
            definitions,
            definitions.Count == 1 ? singleOutputFolderName ?? "NeuesBlazorProjekt" : "NeuesBlazorProjekt",
            logEntries,
            dbContext.ConnectionString,
            dbContext.Provider);
    }

    private static async Task<IReadOnlyList<string>> ResolveDbObjectNamesAsync(DbContextSettings settings)
    {
        var linkedTablePath = Path.Combine(Environment.CurrentDirectory, "AccessExport", "LinkedTables", "LinkedTables.txt");
        if (File.Exists(linkedTablePath))
        {
            var lines = await File.ReadAllLinesAsync(linkedTablePath);
            var linkedObjects = lines
                .Select(line => line.Trim())
                .Where(line => line.StartsWith("SourceTableName:", StringComparison.OrdinalIgnoreCase))
                .Select(line => line["SourceTableName:".Length..].Trim())
                .Select(NormalizeLinkedSourceObjectName)
                .Where(name => !string.IsNullOrWhiteSpace(name))
                .Where(name =>
                {
                    var objectName = name.Split('.', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries).LastOrDefault() ?? name;
                    return !objectName.StartsWith("__", StringComparison.OrdinalIgnoreCase)
                        && !objectName.StartsWith("MSys", StringComparison.OrdinalIgnoreCase)
                        && !objectName.StartsWith("USys", StringComparison.OrdinalIgnoreCase);
                })
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .ToList();

            if (linkedObjects.Count > 0)
            {
                AppLog.Info($"LinkedTables.txt geladen: {linkedObjects.Count} Objekt(e).");
                return linkedObjects;
            }
        }

        if (settings.DbObjectNames.Count > 0)
        {
            AppLog.Info("LinkedTables.txt nicht gefunden oder leer; nutze dbObjects aus dbcontext.json.");
            return settings.DbObjectNames;
        }

        throw new InvalidOperationException("Keine DB-Objekte gefunden. Erwartet: AccessExport\\LinkedTables\\LinkedTables.txt mit SourceTableName-Eintraegen.");
    }

    private static List<ScaffoldDefinition> ResolveDefinitionCollisions(IReadOnlyList<ScaffoldDefinition> definitions)
    {
        var definitionsToDisambiguate = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        CollectDefinitionsForDisambiguation(definitions, definition => definition.Route, "Route", definitionsToDisambiguate);
        CollectDefinitionsForDisambiguation(definitions, definition => definition.PageClassName, "Page-Klasse", definitionsToDisambiguate);
        CollectDefinitionsForDisambiguation(definitions, definition => definition.EntityClassName, "Klassenname", definitionsToDisambiguate);
        CollectDefinitionsForDisambiguation(definitions, definition => definition.ModelClassName, "Klassenname", definitionsToDisambiguate);
        CollectDefinitionsForDisambiguation(definitions, definition => definition.ServiceInterfaceName, "Klassenname", definitionsToDisambiguate);
        CollectDefinitionsForDisambiguation(definitions, definition => definition.ServiceClassName, "Klassenname", definitionsToDisambiguate);
        CollectDefinitionsForDisambiguation(definitions, definition => definition.LookupOptionsClassName, "Klassenname", definitionsToDisambiguate);
        CollectDefinitionsForDisambiguation(definitions, definition => definition.EditDialogClassName, "Klassenname", definitionsToDisambiguate);
        CollectDefinitionsForDisambiguation(definitions.Where(definition => !string.IsNullOrWhiteSpace(definition.ViewClassName)).ToList(), definition => definition.ViewClassName, "Klassenname", definitionsToDisambiguate);

        if (definitionsToDisambiguate.Count == 0)
        {
            return definitions.ToList();
        }

        AppLog.Info($"Disambiguiere Definitionen: {string.Join(", ", definitionsToDisambiguate.OrderBy(value => value, StringComparer.OrdinalIgnoreCase))}");

        return definitions
            .Select(definition => definitionsToDisambiguate.Contains(definition.SourceObjectName)
                ? DisambiguateDefinition(definition)
                : definition)
            .ToList();
    }

    private static void CollectDefinitionsForDisambiguation(
        IReadOnlyList<ScaffoldDefinition> definitions,
        Func<ScaffoldDefinition, string> selector,
        string label,
        ISet<string> definitionsToDisambiguate)
    {
        var collisions = definitions
            .GroupBy(definition => selector(definition), StringComparer.OrdinalIgnoreCase)
            .Where(group => !string.IsNullOrWhiteSpace(group.Key) && group.Count() > 1)
            .ToList();

        foreach (var collision in collisions)
        {
            var involvedObjects = collision
                .Select(definition => definition.SourceObjectName)
                .OrderBy(value => value, StringComparer.OrdinalIgnoreCase)
                .ToList();

            AppLog.Info($"{label}-Kollision erkannt fuer '{collision.Key}' mit Objekten: {string.Join(", ", involvedObjects)}");
            foreach (var involvedObject in involvedObjects)
            {
                definitionsToDisambiguate.Add(involvedObject);
            }
        }
    }

    private static void ValidateDefinitions(IReadOnlyList<ScaffoldDefinition> definitions)
    {
        ValidateUnique(definitions, definition => definition.Route, "Route");
        ValidateUnique(definitions, definition => definition.PageClassName, "Page-Klasse");

        ValidateUnique(definitions, definition => definition.EntityClassName, "Klassenname");
        ValidateUnique(definitions, definition => definition.ModelClassName, "Klassenname");
        ValidateUnique(definitions, definition => definition.ServiceInterfaceName, "Klassenname");
        ValidateUnique(definitions, definition => definition.ServiceClassName, "Klassenname");
        ValidateUnique(definitions, definition => definition.LookupOptionsClassName, "Klassenname");
        ValidateUnique(definitions, definition => definition.EditDialogClassName, "Klassenname");
        ValidateUnique(definitions.Where(definition => !string.IsNullOrWhiteSpace(definition.ViewClassName)).ToList(), definition => definition.ViewClassName, "Klassenname");
    }

    private static void ValidateUnique(IReadOnlyList<ScaffoldDefinition> definitions, Func<ScaffoldDefinition, string> selector, string label)
    {
        var collisions = definitions
            .GroupBy(definition => selector(definition), StringComparer.OrdinalIgnoreCase)
            .Where(group => !string.IsNullOrWhiteSpace(group.Key) && group.Count() > 1)
            .Select(group => $"{group.Key} ({string.Join(", ", group.Select(definition => definition.SourceObjectName).OrderBy(value => value, StringComparer.OrdinalIgnoreCase))})")
            .OrderBy(value => value, StringComparer.OrdinalIgnoreCase)
            .ToList();

        if (collisions.Count > 0)
        {
            throw new InvalidOperationException($"{label}-Kollision erkannt: {string.Join(", ", collisions)}");
        }
    }

    private static ScaffoldDefinition DisambiguateDefinition(ScaffoldDefinition definition)
    {
        var suffix = ToPascalCaseForDefinition(definition.SourceObjectName);
        var routeSuffix = SanitizeRouteSegmentForDefinition(definition.SourceObjectName);

        return definition with
        {
            Route = $"{definition.Route}-{routeSuffix}",
            EntityClassName = definition.EntityClassName + suffix,
            ViewClassName = string.IsNullOrWhiteSpace(definition.ViewClassName) ? definition.ViewClassName : definition.ViewClassName + suffix,
            ServiceInterfaceName = definition.ServiceInterfaceName + suffix,
            ServiceClassName = definition.ServiceClassName + suffix,
            ModelClassName = definition.ModelClassName + suffix,
            LookupOptionsClassName = definition.LookupOptionsClassName + suffix,
            PageClassName = definition.PageClassName + suffix,
            EditDialogClassName = definition.EditDialogClassName + suffix
        };
    }

    private static string ToPascalCaseForDefinition(string value)
        => string.Concat(value
            .Split(['_', '-', '.', ' '], StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries)
            .Select(ToPascalTokenForDefinition));

    private static string ToPascalTokenForDefinition(string token)
    {
        if (token.Equals("ID", StringComparison.OrdinalIgnoreCase))
        {
            return "Id";
        }

        var lower = token.ToLowerInvariant();
        return char.ToUpperInvariant(lower[0]) + lower[1..];
    }

    private static string SanitizeRouteSegmentForDefinition(string value)
        => value.Trim().Trim('"').Replace("\"", string.Empty, StringComparison.Ordinal).Replace('.', '-').Replace('_', '-').ToLowerInvariant();

    private static bool IsMissingPrimaryKeyError(Exception exception)
        => exception is InvalidOperationException invalidOperationException
            && invalidOperationException.Message.Contains("kein Primaerschluessel erkannt", StringComparison.OrdinalIgnoreCase);

    private static bool IsObjectNotFoundError(Exception exception)
        => exception is InvalidOperationException invalidOperationException
            && invalidOperationException.Message.Contains("DB-Objekt nicht gefunden", StringComparison.OrdinalIgnoreCase);

    private static bool IsNotTableOrViewError(Exception exception)
        => exception is InvalidOperationException invalidOperationException
            && invalidOperationException.Message.Contains("kein TABLE/VIEW", StringComparison.OrdinalIgnoreCase);

    private static string NormalizeLinkedSourceObjectName(string value)
    {
        if (string.IsNullOrWhiteSpace(value))
        {
            return string.Empty;
        }

        var trimmed = value.Trim();
        var parts = trimmed
            .Split('.', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries)
            .Select(part => part.Trim().Trim('[', ']', '"'))
            .Where(part => !string.IsNullOrWhiteSpace(part))
            .ToList();

        return parts.Count switch
        {
            0 => string.Empty,
            1 => parts[0],
            _ => $"{parts[^2]}.{parts[^1]}"
        };
    }
}
