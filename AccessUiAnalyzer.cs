using System.Text.RegularExpressions;

internal static class AccessUiAnalyzer
{
    private static readonly Regex BeginObjectRegex = new("^Begin\\s+(Form|Report)\\b", RegexOptions.Compiled | RegexOptions.IgnoreCase);
    private static readonly Regex BeginControlRegex = new("^Begin\\s+([A-Za-z0-9_]+)\\b", RegexOptions.Compiled);
    private static readonly Regex NameRegex = new("^Name\\s*=\\s*\"(?<value>.*)\"$", RegexOptions.Compiled);
    private static readonly Regex ControlSourceRegex = new("^ControlSource\\s*=\\s*\"(?<value>.*)\"$", RegexOptions.Compiled);
    private static readonly Regex CaptionRegex = new("^Caption\\s*=\\s*\"(?<value>.*)\"$", RegexOptions.Compiled);
    private static readonly Regex RecordSourceRegex = new("^RecordSource\\s*=\\s*\"(?<value>.*)\"$", RegexOptions.Compiled);
    private static readonly Regex EventPropertyRegex = new("^(On[A-Za-z0-9_]+|BeforeUpdate|AfterUpdate)\\s*=\\s*\"(?<value>.*)\"$", RegexOptions.Compiled);
    private static readonly Regex ProcRegex = new("^(Private|Public)\\s+(Sub|Function)\\s+(?<name>[A-Za-z0-9_]+)\\s*(?<sig>\\(.*)$", RegexOptions.Compiled | RegexOptions.IgnoreCase);
    private static readonly Regex CallRegex = new("\\b([A-Za-z_][A-Za-z0-9_]*)\\s*(?=\\()", RegexOptions.Compiled);

    public static async Task<AccessAnalysisResult> AnalyzeAsync(string exportRoot, string? formsFilter)
    {
        var formsDir = Path.Combine(exportRoot, "Forms");
        var reportsDir = Path.Combine(exportRoot, "Reports");
        var modulesDir = Path.Combine(exportRoot, "Modules");
        var classModulesDir = Path.Combine(exportRoot, "ClassModules");

        var moduleSources = await LoadVbaSourcesAsync(modulesDir, ".bas");
        var classModuleSources = await LoadVbaSourcesAsync(classModulesDir, ".cls");

        var uiDefinitions = new List<AccessUiDefinition>();
        uiDefinitions.AddRange(await LoadUiDefinitionsAsync(formsDir, AccessUiObjectType.Form, formsFilter));
        uiDefinitions.AddRange(await LoadUiDefinitionsAsync(reportsDir, AccessUiObjectType.Report, formsFilter));

        var codeMaps = uiDefinitions
            .Select(def => BuildCodeMap(def, moduleSources, classModuleSources))
            .ToList();

        return new AccessAnalysisResult(uiDefinitions, codeMaps, moduleSources, classModuleSources);
    }

    private static async Task<List<AccessUiDefinition>> LoadUiDefinitionsAsync(string folder, AccessUiObjectType type, string? filter)
    {
        var definitions = new List<AccessUiDefinition>();
        if (!Directory.Exists(folder))
        {
            return definitions;
        }

        foreach (var file in Directory.EnumerateFiles(folder, "*.txt", SearchOption.TopDirectoryOnly).OrderBy(Path.GetFileName, StringComparer.OrdinalIgnoreCase))
        {
            var name = Path.GetFileNameWithoutExtension(file);
            if (!string.IsNullOrWhiteSpace(filter) && !name.Contains(filter, StringComparison.OrdinalIgnoreCase))
            {
                continue;
            }

            var lines = await File.ReadAllLinesAsync(file);
            definitions.Add(ParseUiDefinition(file, name, type, lines));
        }

        return definitions;
    }

    private static AccessUiDefinition ParseUiDefinition(string sourcePath, string objectName, AccessUiObjectType objectType, IReadOnlyList<string> lines)
    {
        var declaredEvents = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var controls = new List<AccessUiControlDefinition>();
        var stack = new Stack<ControlBuilder>();
        string? recordSource = null;

        var codeStartIndex = lines
            .Select((line, index) => new { line, index })
            .FirstOrDefault(item => item.line.Trim().Equals("CodeBehindForm", StringComparison.OrdinalIgnoreCase))?.index ?? lines.Count;

        for (var i = 0; i < codeStartIndex; i++)
        {
            var trimmed = lines[i].Trim();
            if (trimmed.Length == 0)
            {
                continue;
            }

            if (BeginObjectRegex.IsMatch(trimmed) || BeginControlRegex.IsMatch(trimmed))
            {
                var m = BeginControlRegex.Match(trimmed);
                if (m.Success)
                {
                    stack.Push(new ControlBuilder(m.Groups[1].Value, stack.Count));
                }

                continue;
            }

            if (trimmed.Equals("End", StringComparison.OrdinalIgnoreCase))
            {
                if (stack.Count > 0)
                {
                    var control = stack.Pop().Build();
                    if (IsInterestingControl(control.ControlType))
                    {
                        controls.Add(control);
                    }
                }

                continue;
            }

            if (recordSource is null)
            {
                var rs = RecordSourceRegex.Match(trimmed);
                if (rs.Success)
                {
                    recordSource = rs.Groups["value"].Value;
                }
            }

            if (stack.Count == 0)
            {
                var topEvent = EventPropertyRegex.Match(trimmed);
                if (topEvent.Success && topEvent.Groups["value"].Value.Contains("[Event Procedure]", StringComparison.OrdinalIgnoreCase))
                {
                    declaredEvents.Add(topEvent.Groups[1].Value);
                }

                continue;
            }

            var current = stack.Peek();
            var nameMatch = NameRegex.Match(trimmed);
            if (nameMatch.Success)
            {
                current.Name = nameMatch.Groups["value"].Value;
                continue;
            }

            var sourceMatch = ControlSourceRegex.Match(trimmed);
            if (sourceMatch.Success)
            {
                current.ControlSource = sourceMatch.Groups["value"].Value;
                continue;
            }

            var captionMatch = CaptionRegex.Match(trimmed);
            if (captionMatch.Success)
            {
                current.Caption = captionMatch.Groups["value"].Value;
                continue;
            }

            var eventMatch = EventPropertyRegex.Match(trimmed);
            if (eventMatch.Success && eventMatch.Groups["value"].Value.Contains("[Event Procedure]", StringComparison.OrdinalIgnoreCase))
            {
                var evt = eventMatch.Groups[1].Value;
                current.Events.Add(evt);
                declaredEvents.Add(evt);
            }
        }

        var codeLines = codeStartIndex < lines.Count ? lines.Skip(codeStartIndex + 1).ToList() : new List<string>();
        var procedures = ParseProcedures(codeLines);
        var dependencies = ExtractExternalDependencies(procedures);
        var complexity = DetermineComplexity(procedures, controls, dependencies);

        return new AccessUiDefinition(
            objectType,
            objectName,
            sourcePath,
            recordSource,
            controls,
            declaredEvents.OrderBy(x => x, StringComparer.OrdinalIgnoreCase).ToList(),
            procedures,
            complexity,
            dependencies);
    }

    private static List<AccessEventProcedure> ParseProcedures(IReadOnlyList<string> codeLines)
    {
        var procedures = new List<AccessEventProcedure>();
        AccessProcBuilder? current = null;

        foreach (var rawLine in codeLines)
        {
            var line = rawLine.TrimEnd();
            var trimmed = line.Trim();

            var procMatch = ProcRegex.Match(trimmed);
            if (procMatch.Success)
            {
                current = new AccessProcBuilder(procMatch.Groups["name"].Value, procMatch.Groups["sig"].Value);
                continue;
            }

            if (current is null)
            {
                continue;
            }

            if (trimmed.Equals("End Sub", StringComparison.OrdinalIgnoreCase)
                || trimmed.Equals("End Function", StringComparison.OrdinalIgnoreCase))
            {
                procedures.Add(current.Build());
                current = null;
                continue;
            }

            current.Lines.Add(line);
        }

        return procedures;
    }

    private static IReadOnlyList<string> ExtractExternalDependencies(IReadOnlyList<AccessEventProcedure> procedures)
    {
        var dependencies = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var procedure in procedures)
        {
            foreach (var candidate in procedure.CalledFunctions)
            {
                if (IsVbaKeyword(candidate) || candidate.Equals(procedure.Name, StringComparison.OrdinalIgnoreCase))
                {
                    continue;
                }

                dependencies.Add(candidate);
            }
        }

        return dependencies.OrderBy(x => x, StringComparer.OrdinalIgnoreCase).ToList();
    }

    private static AccessCodeMap BuildCodeMap(
        AccessUiDefinition ui,
        IReadOnlyDictionary<string, string> moduleSources,
        IReadOnlyDictionary<string, string> classModuleSources)
    {
        var moduleDependencies = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var classDependencies = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var dbCalls = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        foreach (var dependency in ui.ExternalDependencies)
        {
            foreach (var module in moduleSources)
            {
                if (module.Value.Contains(dependency + "(", StringComparison.OrdinalIgnoreCase)
                    || module.Value.Contains(" " + dependency + " ", StringComparison.OrdinalIgnoreCase))
                {
                    moduleDependencies.Add(module.Key);
                }
            }

            foreach (var cls in classModuleSources)
            {
                if (cls.Value.Contains(dependency + "(", StringComparison.OrdinalIgnoreCase)
                    || cls.Value.Contains(" " + dependency + " ", StringComparison.OrdinalIgnoreCase))
                {
                    classDependencies.Add(cls.Key);
                }
            }
        }

        foreach (var procedure in ui.EventProcedures)
        {
            foreach (var line in procedure.Lines)
            {
                if (line.Contains("SPRecordsource", StringComparison.OrdinalIgnoreCase)
                    || line.Contains("SPRecordset", StringComparison.OrdinalIgnoreCase)
                    || line.Contains("CurrentDb", StringComparison.OrdinalIgnoreCase)
                    || line.Contains("DLookup", StringComparison.OrdinalIgnoreCase)
                    || line.Contains("OpenRecordset", StringComparison.OrdinalIgnoreCase))
                {
                    dbCalls.Add(line.Trim());
                }
            }
        }

        var recommendations = BuildRecommendations(ui, moduleDependencies, classDependencies, dbCalls);

        return new AccessCodeMap(
            ui.Name,
            ui.ObjectType,
            ui.EventProcedures,
            moduleDependencies.OrderBy(x => x, StringComparer.OrdinalIgnoreCase).ToList(),
            classDependencies.OrderBy(x => x, StringComparer.OrdinalIgnoreCase).ToList(),
            dbCalls.OrderBy(x => x, StringComparer.OrdinalIgnoreCase).Take(40).ToList(),
            recommendations);
    }

    private static IReadOnlyList<string> BuildRecommendations(
        AccessUiDefinition ui,
        IReadOnlyCollection<string> moduleDependencies,
        IReadOnlyCollection<string> classDependencies,
        IReadOnlyCollection<string> dbCalls)
    {
        var result = new List<string>();
        if (dbCalls.Count > 0)
        {
            result.Add("DB-/SP-Logik in dedizierten Service (Repository + DTO) auslagern.");
        }

        if (ui.Controls.Any(c => c.ControlType.Equals("Subform", StringComparison.OrdinalIgnoreCase)))
        {
            result.Add("Subforms als eigenstaendige Blazor-Komponenten modellieren und per Parameter koppeln.");
        }

        if (ui.EventProcedures.Any(p => p.UsesDoCmd))
        {
            result.Add("DoCmd-Navigation/Dialoge auf NavigationManager + DialogService ueberfuehren.");
        }

        if (moduleDependencies.Count + classDependencies.Count > 0)
        {
            result.Add("Gemeinsame VBA-Helfer als C#-Domain/Utility-Services neu schneiden, keine 1:1-Portierung.");
        }

        if (result.Count == 0)
        {
            result.Add("Ereignisse primär als UI-State-Aktionen in der Razor-CodeBehind-Klasse abbilden.");
        }

        return result;
    }

    private static MigrationComplexity DetermineComplexity(
        IReadOnlyList<AccessEventProcedure> procedures,
        IReadOnlyList<AccessUiControlDefinition> controls,
        IReadOnlyList<string> dependencies)
    {
        var score = 0;
        score += Math.Min(6, procedures.Count / 3);
        score += Math.Min(4, controls.Count / 15);
        score += Math.Min(4, dependencies.Count / 8);
        score += procedures.Count(p => p.UsesDbAccess);
        score += procedures.Count(p => p.UsesDoCmd);

        return score switch
        {
            <= 3 => MigrationComplexity.Low,
            <= 8 => MigrationComplexity.Medium,
            _ => MigrationComplexity.High
        };
    }

    private static bool IsInterestingControl(string controlType)
        => controlType.Equals("TextBox", StringComparison.OrdinalIgnoreCase)
            || controlType.Equals("ComboBox", StringComparison.OrdinalIgnoreCase)
            || controlType.Equals("CommandButton", StringComparison.OrdinalIgnoreCase)
            || controlType.Equals("Subform", StringComparison.OrdinalIgnoreCase)
            || controlType.Equals("CheckBox", StringComparison.OrdinalIgnoreCase);

    private static bool IsVbaKeyword(string value)
    {
        string[] keywords =
        [
            "if", "then", "else", "elseif", "for", "next", "while", "wend", "with", "select", "case", "call",
            "msgbox", "nz", "len", "trim", "replace", "cstr", "clng", "cdbl", "format", "isnull", "not", "and", "or"
        ];

        return keywords.Contains(value, StringComparer.OrdinalIgnoreCase);
    }

    private static async Task<Dictionary<string, string>> LoadVbaSourcesAsync(string folder, string extension)
    {
        var result = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        if (!Directory.Exists(folder))
        {
            return result;
        }

        foreach (var file in Directory.EnumerateFiles(folder, "*" + extension, SearchOption.TopDirectoryOnly))
        {
            result[Path.GetFileName(file)] = await File.ReadAllTextAsync(file);
        }

        return result;
    }

    private sealed class ControlBuilder(string controlType, int nestingLevel)
    {
        public string ControlType { get; } = controlType;
        public int NestingLevel { get; } = nestingLevel;
        public string Name { get; set; } = string.Empty;
        public string? ControlSource { get; set; }
        public string? Caption { get; set; }
        public HashSet<string> Events { get; } = new(StringComparer.OrdinalIgnoreCase);

        public AccessUiControlDefinition Build()
            => new(ControlType, string.IsNullOrWhiteSpace(Name) ? $"Unnamed{ControlType}" : Name, ControlSource, Caption, Events.OrderBy(x => x, StringComparer.OrdinalIgnoreCase).ToList(), NestingLevel);
    }

    private sealed class AccessProcBuilder(string name, string signature)
    {
        public string Name { get; } = name;
        public string Signature { get; } = signature;
        public List<string> Lines { get; } = [];

        public AccessEventProcedure Build()
        {
            var calledFunctions = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (var line in Lines)
            {
                foreach (Match match in CallRegex.Matches(line))
                {
                    calledFunctions.Add(match.Groups[1].Value);
                }
            }

            var hasErrorHandling = Lines.Any(line => line.Contains("On Error", StringComparison.OrdinalIgnoreCase)
                || line.Contains("Resume", StringComparison.OrdinalIgnoreCase));
            var usesDb = Lines.Any(line => line.Contains("CurrentDb", StringComparison.OrdinalIgnoreCase)
                || line.Contains("Recordset", StringComparison.OrdinalIgnoreCase)
                || line.Contains("DLookup", StringComparison.OrdinalIgnoreCase)
                || line.Contains("SPRecord", StringComparison.OrdinalIgnoreCase));
            var usesDoCmd = Lines.Any(line => line.Contains("DoCmd.", StringComparison.OrdinalIgnoreCase));
            var usesSp = Lines.Any(line => line.Contains("SPRecordsource", StringComparison.OrdinalIgnoreCase)
                || line.Contains("SPRecordset", StringComparison.OrdinalIgnoreCase));

            return new AccessEventProcedure(
                Name,
                Signature,
                Lines.Select(line => line.TrimEnd()).ToList(),
                calledFunctions.OrderBy(x => x, StringComparer.OrdinalIgnoreCase).ToList(),
                hasErrorHandling,
                usesDb,
                usesDoCmd,
                usesSp);
        }
    }
}