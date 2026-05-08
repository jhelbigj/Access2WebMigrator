using System.Text;
using System.Text.Json;
using System.Text.RegularExpressions;
using System.Globalization;

internal static class AccessMigrationArtifactsWriter
{
    private static readonly Regex OpenFormRegex = new("DoCmd\\.OpenForm\\s+\"(?<target>[^\"]+)\"", RegexOptions.Compiled | RegexOptions.IgnoreCase);

    public static async Task WriteAsync(AccessAnalysisResult analysis, string outputRoot, bool generateStubs)
    {
        var analysisRoot = Path.Combine(outputRoot, "AccessUiAnalysis");
        Directory.CreateDirectory(analysisRoot);

        var summary = BuildSummary(analysis);
        var jsonOptions = new JsonSerializerOptions { WriteIndented = true };
        await File.WriteAllTextAsync(Path.Combine(analysisRoot, "migration-summary.json"), JsonSerializer.Serialize(summary, jsonOptions));

        foreach (var definition in analysis.UiDefinitions)
        {
            var codeMap = analysis.CodeMaps.First(x => x.ObjectName.Equals(definition.Name, StringComparison.OrdinalIgnoreCase) && x.ObjectType == definition.ObjectType);
            var mdPath = Path.Combine(analysisRoot, $"{SanitizeFileName(definition.Name)}_migration.md");
            await File.WriteAllTextAsync(mdPath, RenderMigrationMarkdown(definition, codeMap));
        }

        var menuModel = BuildMenuModel(analysis);
        await File.WriteAllTextAsync(Path.Combine(analysisRoot, "generated-menu.json"), JsonSerializer.Serialize(menuModel, jsonOptions));

        if (!generateStubs)
        {
            return;
        }

        var formsRoot = Path.Combine(outputRoot, "App", "Web", "Components", "Pages", "GeneratedForms");
        var reportsRoot = Path.Combine(outputRoot, "App", "Web", "Components", "Pages", "GeneratedReports");
        var navRoot = Path.Combine(outputRoot, "App", "Web", "Components", "Navigation");
        Directory.CreateDirectory(formsRoot);
        Directory.CreateDirectory(reportsRoot);
        Directory.CreateDirectory(navRoot);

        foreach (var definition in analysis.UiDefinitions)
        {
            var targetRoot = definition.ObjectType == AccessUiObjectType.Form ? formsRoot : reportsRoot;
            var className = BuildClassName(definition);
            var fileName = SanitizeFileName(className);
            await File.WriteAllTextAsync(Path.Combine(targetRoot, fileName + ".razor"), RenderRazorStub(definition, className));
            await File.WriteAllTextAsync(Path.Combine(targetRoot, fileName + ".razor.cs"), RenderCodeBehindStub(definition, className));
        }

        await File.WriteAllTextAsync(Path.Combine(navRoot, "GeneratedAccessSideMenu.razor"), RenderSideMenu(menuModel));
    }

    private static object BuildSummary(AccessAnalysisResult analysis)
    {
        var forms = analysis.UiDefinitions.Where(x => x.ObjectType == AccessUiObjectType.Form).ToList();
        var reports = analysis.UiDefinitions.Where(x => x.ObjectType == AccessUiObjectType.Report).ToList();

        return new
        {
            generatedAt = DateTimeOffset.UtcNow,
            forms = forms.Count,
            reports = reports.Count,
            complexity = new
            {
                low = analysis.UiDefinitions.Count(x => x.Complexity == MigrationComplexity.Low),
                medium = analysis.UiDefinitions.Count(x => x.Complexity == MigrationComplexity.Medium),
                high = analysis.UiDefinitions.Count(x => x.Complexity == MigrationComplexity.High)
            },
            totals = new
            {
                controls = analysis.UiDefinitions.Sum(x => x.Controls.Count),
                eventProcedures = analysis.UiDefinitions.Sum(x => x.EventProcedures.Count),
                moduleFiles = analysis.ModuleSources.Count,
                classModuleFiles = analysis.ClassModuleSources.Count
            },
            objects = analysis.UiDefinitions
                .Select(x => new
                {
                    x.Name,
                    objectType = x.ObjectType.ToString(),
                    complexity = x.Complexity.ToString(),
                    controls = x.Controls.Count,
                    events = x.DeclaredEvents.Count,
                    procedures = x.EventProcedures.Count,
                    recordSource = x.RecordSource,
                    route = BuildRoute(x)
                })
                .OrderBy(x => x.Name, StringComparer.OrdinalIgnoreCase)
                .ToList()
        };
    }

    private static object BuildMenuModel(AccessAnalysisResult analysis)
    {
        var forms = analysis.UiDefinitions.Where(x => x.ObjectType == AccessUiObjectType.Form).ToList();
        var reports = analysis.UiDefinitions.Where(x => x.ObjectType == AccessUiObjectType.Report).ToList();
        var formNames = new HashSet<string>(forms.Select(f => f.Name), StringComparer.OrdinalIgnoreCase);

        var incomingCount = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        var outgoingCount = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);

        foreach (var form in forms)
        {
            var outgoing = ExtractOpenFormTargets(form)
                .Where(target => formNames.Contains(target))
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .ToList();

            outgoingCount[form.Name] = outgoing.Count;
            foreach (var target in outgoing)
            {
                incomingCount[target] = incomingCount.TryGetValue(target, out var cnt) ? cnt + 1 : 1;
            }
        }

        var items = forms
            .Select(form => new
            {
                name = form.Name,
                route = BuildRoute(form),
                group = DetermineMenuGroup(form.Name),
                complexity = form.Complexity.ToString(),
                incomingLinks = incomingCount.GetValueOrDefault(form.Name),
                outgoingLinks = outgoingCount.GetValueOrDefault(form.Name)
            })
            .OrderBy(item => MenuGroupOrder(item.group))
            .ThenByDescending(item => item.incomingLinks)
            .ThenBy(item => item.name, StringComparer.OrdinalIgnoreCase)
            .ToList();

        var reportItems = reports
            .Select(report => new
            {
                name = report.Name,
                route = BuildRoute(report),
                group = "Reports",
                complexity = report.Complexity.ToString()
            })
            .OrderBy(item => item.name, StringComparer.OrdinalIgnoreCase)
            .ToList();

        var groups = items
            .GroupBy(x => x.group)
            .OrderBy(group => MenuGroupOrder(group.Key))
            .Select(group => new
            {
                group = group.Key,
                count = group.Count(),
                items = group.ToList()
            })
            .ToList();

        return new
        {
            generatedAt = DateTimeOffset.UtcNow,
            groups,
            reports = reportItems
        };
    }

    private static List<string> ExtractOpenFormTargets(AccessUiDefinition definition)
    {
        var targets = new List<string>();
        foreach (var procedure in definition.EventProcedures)
        {
            foreach (var line in procedure.Lines)
            {
                foreach (Match match in OpenFormRegex.Matches(line))
                {
                    targets.Add(match.Groups["target"].Value.Trim());
                }
            }
        }

        return targets;
    }

    private static string DetermineMenuGroup(string formName)
    {
        if (Regex.IsMatch(formName, "^(frm|Form_)", RegexOptions.IgnoreCase))
        {
            return "System/Dialoge";
        }

        if (Regex.IsMatch(formName, "^(Menü|Menu|Hauptmenü|MaStRMenu|SAP_Menue)", RegexOptions.IgnoreCase))
        {
            return "Start & Navigation";
        }

        if (Regex.IsMatch(formName, "^(Liste_|Optionen|Regionalstruktur|Userverwaltung|Benutzerverwaltung|Netzpunkte_Anfragen|Messpreisprodukte|Verguetung|Verträge|Verbrauchsstellen|Komponenten|Zaehler|Zertifikate|Schriftverkehr)", RegexOptions.IgnoreCase))
        {
            return "Stammdaten & Listen";
        }

        if (Regex.IsMatch(formName, "^(SAP_|Sap_|NBP|QS_|Techn_|Anlagen|Anl_|Anschlussobjekt|Auftraege|AOLoeschen|Direktvermarktung|Pivot_|Suche_|Stichtag_|Test_|Uebersicht_)", RegexOptions.IgnoreCase))
        {
            return "Fachprozesse";
        }

        return "Sonstiges";
    }

    private static int MenuGroupOrder(string group)
        => group switch
        {
            "Start & Navigation" => 0,
            "Fachprozesse" => 1,
            "Stammdaten & Listen" => 2,
            "System/Dialoge" => 3,
            "Sonstiges" => 4,
            _ => 5
        };

    private static string RenderMigrationMarkdown(AccessUiDefinition definition, AccessCodeMap codeMap)
    {
        var sb = new StringBuilder();
        sb.AppendLine($"# Migration {definition.Name}");
        sb.AppendLine();
        sb.AppendLine($"- Objekt: `{definition.ObjectType}`");
        sb.AppendLine($"- Komplexitaet: `{definition.Complexity}`");
        sb.AppendLine($"- Source: `{definition.SourcePath}`");
        sb.AppendLine($"- Route: `{BuildRoute(definition)}`");
        if (!string.IsNullOrWhiteSpace(definition.RecordSource))
        {
            sb.AppendLine($"- RecordSource: `{definition.RecordSource}`");
        }

        sb.AppendLine();
        sb.AppendLine("## Events");
        foreach (var evt in definition.DeclaredEvents.OrderBy(x => x, StringComparer.OrdinalIgnoreCase))
        {
            sb.AppendLine($"- `{evt}`");
        }

        sb.AppendLine();
        sb.AppendLine("## Event Procedures");
        foreach (var proc in definition.EventProcedures)
        {
            sb.AppendLine($"- `{proc.Name}`: Calls={proc.CalledFunctions.Count}, Db={proc.UsesDbAccess}, DoCmd={proc.UsesDoCmd}, ErrorHandling={proc.HasErrorHandling}");
        }

        sb.AppendLine();
        sb.AppendLine("## Dependencies");
        sb.AppendLine("- Modules: " + (codeMap.ModuleDependencies.Count == 0 ? "-" : string.Join(", ", codeMap.ModuleDependencies)));
        sb.AppendLine("- ClassModules: " + (codeMap.ClassModuleDependencies.Count == 0 ? "-" : string.Join(", ", codeMap.ClassModuleDependencies)));

        sb.AppendLine();
        sb.AppendLine("## DB/SP Calls");
        if (codeMap.DbCalls.Count == 0)
        {
            sb.AppendLine("- Keine direkten DB-/SP-Aufrufe erkannt");
        }
        else
        {
            foreach (var call in codeMap.DbCalls)
            {
                sb.AppendLine($"- `{call}`");
            }
        }

        sb.AppendLine();
        sb.AppendLine("## Porting-Empfehlungen");
        foreach (var recommendation in codeMap.PortingRecommendations)
        {
            sb.AppendLine($"- {recommendation}");
        }

        return sb.ToString();
    }

    private static string RenderRazorStub(AccessUiDefinition definition, string className)
    {
        var route = BuildRoute(definition);
        var componentNamespace = BuildComponentNamespace(definition);

        var sb = new StringBuilder();
        sb.AppendLine($"@page \"{route}\"");
        sb.AppendLine($"@namespace {componentNamespace}");
        sb.AppendLine();
        sb.AppendLine("<h3>@Title</h3>");
        sb.AppendLine("<p class=\"text-muted\">Auto-generierter Stub aus Access-Export.</p>");
        sb.AppendLine();

        if (definition.ObjectType == AccessUiObjectType.Report)
        {
            sb.AppendLine("<div class=\"mb-3\">");
            sb.AppendLine("    <label>Filter</label>");
            sb.AppendLine("    <input class=\"form-control\" @bind=\"ReportFilter\" />");
            sb.AppendLine("    <button class=\"btn btn-primary mt-2\" @onclick=\"ApplyFilterAsync\">Filter anwenden</button>");
            sb.AppendLine("</div>");
            sb.AppendLine();
        }

        sb.AppendLine("<div class=\"row g-2\">");
        foreach (var control in definition.Controls.Take(80))
        {
            sb.AppendLine("  <div class=\"col-12\">");
            sb.AppendLine($"    <div class=\"border rounded p-2\"><strong>{Escape(control.ControlType)}</strong> - {Escape(control.Name)}{RenderControlSuffix(control)}</div>");
            sb.AppendLine("  </div>");
        }
        sb.AppendLine("</div>");

        return sb.ToString();
    }

    private static string RenderCodeBehindStub(AccessUiDefinition definition, string className)
    {
        var componentNamespace = BuildComponentNamespace(definition);
        var sb = new StringBuilder();
        var usedMemberNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            className,
            "Title",
            "ReportFilter",
            "ApplyFilterAsync"
        };

        sb.AppendLine("using Microsoft.AspNetCore.Components;");
        sb.AppendLine();
        sb.AppendLine($"namespace {componentNamespace};");
        sb.AppendLine();
        sb.AppendLine($"public partial class {className} : ComponentBase");
        sb.AppendLine("{");
        sb.AppendLine($"    protected string Title => \"{Escape(definition.Name)} ({definition.ObjectType})\";");
        sb.AppendLine("    protected string ReportFilter { get; set; } = string.Empty;");
        sb.AppendLine();
        sb.AppendLine("    // TODO: Diese Methoden enthalten nur Migrations-Stubs.");

        foreach (var proc in definition.EventProcedures.Take(150))
        {
            var methodName = BuildUniqueEventMethodName(proc.Name, usedMemberNames);
            sb.AppendLine($"    protected Task {methodName}Async()");
            sb.AppendLine("    {");
            sb.AppendLine($"        // TODO: Portierung aus Access VBA: {Escape(proc.Name)}{Escape(proc.Signature)}");
            if (proc.CalledFunctions.Count > 0)
            {
                sb.AppendLine($"        // Abhaengigkeiten: {Escape(string.Join(", ", proc.CalledFunctions.Take(12)))}");
            }

            if (proc.UsesDbAccess)
            {
                sb.AppendLine("        // TODO: DB-Logik in Application-Service auslagern.");
            }

            if (proc.UsesDoCmd)
            {
                sb.AppendLine("        // TODO: DoCmd-Aufruf auf Navigation/Dialog-Service mappen.");
            }

            sb.AppendLine("        return Task.CompletedTask;");
            sb.AppendLine("    }");
            sb.AppendLine();
        }

        sb.AppendLine("    protected Task ApplyFilterAsync() => Task.CompletedTask;");
        sb.AppendLine("}");
        return sb.ToString();
    }

    private static string BuildUniqueEventMethodName(string rawName, HashSet<string> usedMemberNames)
    {
        var baseName = ToPascal(rawName);
        if (string.IsNullOrWhiteSpace(baseName))
        {
            baseName = "Event";
        }

        var candidate = baseName;
        var index = 2;
        while (usedMemberNames.Contains(candidate) || usedMemberNames.Contains(candidate + "Async"))
        {
            candidate = baseName + "Handler" + index.ToString(CultureInfo.InvariantCulture);
            index++;
        }

        usedMemberNames.Add(candidate);
        usedMemberNames.Add(candidate + "Async");
        return candidate;
    }

    private static string RenderSideMenu(object menuModel)
    {
        using var doc = JsonDocument.Parse(JsonSerializer.Serialize(menuModel));
        var groups = doc.RootElement.GetProperty("groups");
        var reports = doc.RootElement.GetProperty("reports");

        var sb = new StringBuilder();
        sb.AppendLine("<nav class=\"generated-access-side-menu\">");

        foreach (var group in groups.EnumerateArray())
        {
            sb.AppendLine($"  <h5>{group.GetProperty("group").GetString()}</h5>");
            sb.AppendLine("  <ul>");
            foreach (var item in group.GetProperty("items").EnumerateArray())
            {
                var name = item.GetProperty("name").GetString();
                var route = item.GetProperty("route").GetString();
                sb.AppendLine($"    <li><a href=\"{route}\">{name}</a></li>");
            }
            sb.AppendLine("  </ul>");
        }

        if (reports.GetArrayLength() > 0)
        {
            sb.AppendLine("  <h5>Reports</h5>");
            sb.AppendLine("  <ul>");
            foreach (var report in reports.EnumerateArray())
            {
                var name = report.GetProperty("name").GetString();
                var route = report.GetProperty("route").GetString();
                sb.AppendLine($"    <li><a href=\"{route}\">{name}</a></li>");
            }
            sb.AppendLine("  </ul>");
        }

        sb.AppendLine("</nav>");
        return sb.ToString();
    }

    private static string RenderControlSuffix(AccessUiControlDefinition control)
    {
        var parts = new List<string>();
        if (!string.IsNullOrWhiteSpace(control.Caption))
        {
            parts.Add("Caption=" + control.Caption);
        }

        if (!string.IsNullOrWhiteSpace(control.ControlSource))
        {
            parts.Add("Source=" + control.ControlSource);
        }

        if (control.Events.Count > 0)
        {
            parts.Add("Events=" + string.Join(",", control.Events));
        }

        return parts.Count == 0 ? string.Empty : " (" + Escape(string.Join(" | ", parts)) + ")";
    }

    private static string BuildClassName(AccessUiDefinition definition)
        => ToPascal(SanitizeFileName(definition.Name)) + (definition.ObjectType == AccessUiObjectType.Form ? "GeneratedForm" : "GeneratedReport");

    private static string BuildRoute(AccessUiDefinition definition)
    {
        var routePrefix = definition.ObjectType == AccessUiObjectType.Form ? "access-form" : "access-report";
        return "/" + routePrefix + "/" + ToRoute(definition.Name);
    }

    private static string BuildComponentNamespace(AccessUiDefinition definition)
        => definition.ObjectType == AccessUiObjectType.Form
            ? "Itp.App.Web.Components.Pages.GeneratedForms"
            : "Itp.App.Web.Components.Pages.GeneratedReports";

    private static string ToRoute(string input)
    {
        var normalized = RemoveDiacritics(input);
        return string.Concat(normalized.Select(ch => char.IsLetterOrDigit(ch) ? char.ToLowerInvariant(ch) : '-'))
            .Replace("--", "-")
            .Trim('-');
    }

    private static string RemoveDiacritics(string value)
    {
        var normalized = value.Normalize(NormalizationForm.FormD);
        var sb = new StringBuilder(normalized.Length);
        foreach (var ch in normalized)
        {
            var category = CharUnicodeInfo.GetUnicodeCategory(ch);
            if (category != UnicodeCategory.NonSpacingMark)
            {
                sb.Append(ch);
            }
        }

        return sb.ToString().Normalize(NormalizationForm.FormC);
    }

    private static string ToPascal(string input)
        => string.Concat(input.Split(['_', '-', ' ', '.'], StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries)
            .Select(x => char.ToUpperInvariant(x[0]) + x[1..].ToLowerInvariant()));

    private static string Escape(string value)
        => value.Replace("\"", "\\\"", StringComparison.Ordinal);

    private static string SanitizeFileName(string value)
    {
        var invalidChars = Path.GetInvalidFileNameChars();
        var filtered = new string(value.Where(ch => !invalidChars.Contains(ch)).ToArray());
        return filtered.Replace(' ', '_');
    }
}
