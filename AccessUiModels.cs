internal enum AccessUiObjectType
{
    Form,
    Report
}

internal enum MigrationComplexity
{
    Low,
    Medium,
    High
}

internal sealed record AccessUiControlDefinition(
    string ControlType,
    string Name,
    string? ControlSource,
    string? Caption,
    IReadOnlyList<string> Events,
    int NestingLevel);

internal sealed record AccessEventProcedure(
    string Name,
    string Signature,
    IReadOnlyList<string> Lines,
    IReadOnlyList<string> CalledFunctions,
    bool HasErrorHandling,
    bool UsesDbAccess,
    bool UsesDoCmd,
    bool UsesStoredProcedureCall);

internal sealed record AccessUiDefinition(
    AccessUiObjectType ObjectType,
    string Name,
    string SourcePath,
    string? RecordSource,
    IReadOnlyList<AccessUiControlDefinition> Controls,
    IReadOnlyList<string> DeclaredEvents,
    IReadOnlyList<AccessEventProcedure> EventProcedures,
    MigrationComplexity Complexity,
    IReadOnlyList<string> ExternalDependencies);

internal sealed record AccessCodeMap(
    string ObjectName,
    AccessUiObjectType ObjectType,
    IReadOnlyList<AccessEventProcedure> EventHandlers,
    IReadOnlyList<string> ModuleDependencies,
    IReadOnlyList<string> ClassModuleDependencies,
    IReadOnlyList<string> DbCalls,
    IReadOnlyList<string> PortingRecommendations);

internal sealed record AccessAnalysisResult(
    IReadOnlyList<AccessUiDefinition> UiDefinitions,
    IReadOnlyList<AccessCodeMap> CodeMaps,
    IReadOnlyDictionary<string, string> ModuleSources,
    IReadOnlyDictionary<string, string> ClassModuleSources);