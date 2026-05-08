internal sealed record CommandArguments(
    string? OutputPath,
    bool Force,
    bool ShowHelp,
    bool CheckConnection,
    bool AnalyzeAccessUi,
    bool GenerateBlazorUiStubs,
    string? FormsFilter,
    string? AccessDbPath,
    bool Debug)
{
    public static CommandArguments Parse(IReadOnlyList<string> args)
    {
        if (args.Count == 0 || args.Contains("--help", StringComparer.OrdinalIgnoreCase) || args.Contains("-h", StringComparer.OrdinalIgnoreCase))
        {
            return new CommandArguments(null, true, true, false, true, true, string.Empty, null, false);
        }

        string? output = null;
        var force = true;
        var checkConnection = false;
        var analyzeAccessUi = true;
        var generateBlazorUiStubs = true;
        string? formsFilter = string.Empty;
        string? accessDbPath = null;
        var debug = false;

        for (var index = 0; index < args.Count; index++)
        {
            var argument = args[index];

            if (argument.StartsWith("--output=", StringComparison.Ordinal))
            {
                output = TryGetOptionValue(argument, "--output");
                continue;
            }

            switch (argument)
            {
                case "--output":
                    output = RequireValue(args, ++index, "--output");
                    break;
                case "--force":
                    force = true;
                    break;
                case "--check-connection":
                    checkConnection = true;
                    break;
                case "--analyze-access-ui":
                    analyzeAccessUi = true;
                    break;
                case "--generate-blazor-ui-stubs":
                    generateBlazorUiStubs = true;
                    break;
                case "--debug":
                    debug = true;
                    break;
                case "--forms-filter":
                    formsFilter = RequireValue(args, ++index, "--forms-filter");
                    break;
                case "--access-db-path":
                    accessDbPath = RequireValue(args, ++index, "--access-db-path");
                    break;
                case var _ when argument.StartsWith("--forms-filter=", StringComparison.Ordinal):
                    formsFilter = TryGetOptionValue(argument, "--forms-filter");
                    break;
                case var _ when argument.StartsWith("--access-db-path=", StringComparison.Ordinal):
                    accessDbPath = TryGetOptionValue(argument, "--access-db-path");
                    break;
                default:
                    throw new InvalidOperationException($"Unbekanntes Argument: {argument}");
            }
        }

        if (generateBlazorUiStubs)
        {
            analyzeAccessUi = true;
        }

        return new CommandArguments(
            output,
            force,
            false,
            checkConnection,
            analyzeAccessUi,
            generateBlazorUiStubs,
            formsFilter,
            accessDbPath,
            debug);
    }

    private static string RequireValue(IReadOnlyList<string> args, int index, string option)
    {
        if (index >= args.Count || string.IsNullOrWhiteSpace(args[index]))
        {
            throw new InvalidOperationException($"Fuer {option} fehlt ein Wert.");
        }

        return args[index];
    }

    private static string? TryGetOptionValue(string argument, string option)
    {
        var prefix = option + "=";
        return argument.StartsWith(prefix, StringComparison.Ordinal)
            ? argument[prefix.Length..]
            : null;
    }
}

internal sealed record LoadedDefinitions(IReadOnlyList<ScaffoldDefinition> Definitions, string OutputFolderName, IReadOnlyList<string> LogEntries, string ConnectionString, DataProvider Provider);
