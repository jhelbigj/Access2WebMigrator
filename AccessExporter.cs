using System.Runtime.InteropServices;
using System.Runtime.Versioning;
using System.Text;

internal static class AccessExporter
{
    private const int AcForm = 2;
    private const int AcReport = 3;
    private const int AcMacro = 4;
    internal static Action<string>? TableProgressReporter { get; set; }

    [SupportedOSPlatform("windows")]
    public static AccessExportRunResult Run(CommandArguments arguments)
    {
        if (!OperatingSystem.IsWindows())
        {
            AppLog.Error("Access-Export wird nur unter Windows unterstuetzt.");
            return new AccessExportRunResult(false, null, null);
        }

        if (string.IsNullOrWhiteSpace(arguments.AccessDbPath))
        {
            AppLog.Error("Fuer --export-access-source ist --access-db-path erforderlich.");
            return new AccessExportRunResult(false, null, null);
        }

        var dbPath = Path.GetFullPath(arguments.AccessDbPath);
        var exportPath = Path.Combine(Environment.CurrentDirectory, "AccessExport");

        try
        {
            ExportAccessDatabase(dbPath, exportPath);
            return new AccessExportRunResult(true, dbPath, exportPath);
        }
        catch (Exception exception)
        {
            AppLog.Error("Fehler beim Access-Export.", exception);
            return new AccessExportRunResult(false, dbPath, exportPath);
        }
    }

    private static void ExportAccessDatabase(string dbPath, string exportRoot)
    {
        if (!File.Exists(dbPath))
        {
            throw new FileNotFoundException("DB nicht gefunden", dbPath);
        }

        Directory.CreateDirectory(exportRoot);
        Directory.CreateDirectory(Path.Combine(exportRoot, "Forms"));
        Directory.CreateDirectory(Path.Combine(exportRoot, "Reports"));
        Directory.CreateDirectory(Path.Combine(exportRoot, "Modules"));
        Directory.CreateDirectory(Path.Combine(exportRoot, "Macros"));
        Directory.CreateDirectory(Path.Combine(exportRoot, "Tables_Data"));
        Directory.CreateDirectory(Path.Combine(exportRoot, "Tables_Definitions"));
        Directory.CreateDirectory(Path.Combine(exportRoot, "Queries"));
        Directory.CreateDirectory(Path.Combine(exportRoot, "LinkedTables"));
        Directory.CreateDirectory(Path.Combine(exportRoot, "ClassModules"));

        dynamic? access = null;

        try
        {
            #pragma warning disable CA1416
            var accessType = Type.GetTypeFromProgID("Access.Application")
                ?? throw new InvalidOperationException("Access.Application COM-Objekt nicht verfuegbar. Microsoft Access muss installiert sein.");
            #pragma warning restore CA1416

            access = Activator.CreateInstance(accessType)
                ?? throw new InvalidOperationException("Access.Application konnte nicht gestartet werden.");
            access.Visible = false;
            access.OpenCurrentDatabase(dbPath);

            ExportObjects(access, access.CurrentProject.AllForms, AcForm, Path.Combine(exportRoot, "Forms"), ".txt");
            ExportObjects(access, access.CurrentProject.AllReports, AcReport, Path.Combine(exportRoot, "Reports"), ".txt");
            ExportObjects(access, access.CurrentProject.AllMacros, AcMacro, Path.Combine(exportRoot, "Macros"), ".txt");

            ExportVBComponents(access, exportRoot);
            ExportQueries(access, Path.Combine(exportRoot, "Queries"));
            ExportTables(access, exportRoot);
            ExportLinkedTables(access, exportRoot);
        }
        finally
        {
            try { access?.CloseCurrentDatabase(); } catch { }
            try { access?.Quit(); } catch { }

            if (access is not null)
            {
                Marshal.FinalReleaseComObject(access);
            }
        }
    }

    private static void ExportObjects(dynamic access, dynamic objects, int objectType, string folder, string extension)
    {
        foreach (dynamic obj in objects)
        {
            string name = obj.Name;
            if (!IsUserObjectName(name))
            {
                continue;
            }

            var filePath = Path.Combine(folder, MakeSafeFileName(name) + extension);
            access.SaveAsText(objectType, name, filePath);
        }
    }

    private static void ExportQueries(dynamic access, string folder)
    {
        dynamic db = access.CurrentDb();

        foreach (dynamic qdf in db.QueryDefs)
        {
            string name = qdf.Name;
            if (name.StartsWith("~", StringComparison.OrdinalIgnoreCase))
            {
                continue;
            }

            var filePath = Path.Combine(folder, MakeSafeFileName(name) + ".sql");
            File.WriteAllText(filePath, (string)qdf.SQL, new UTF8Encoding(encoderShouldEmitUTF8Identifier: true));
        }
    }

    private static void ExportTables(dynamic access, string exportRoot)
    {
        dynamic db = access.CurrentDb();

        foreach (dynamic tdf in db.TableDefs)
        {
            string name = tdf.Name;
            if (!IsUserObjectName(name) || IsLinkedTable(tdf))
            {
                continue;
            }

            TableProgressReporter?.Invoke(name);
            ExportTableData(db, name, Path.Combine(exportRoot, "Tables_Data"));
            ExportTableDefinition(db, tdf, Path.Combine(exportRoot, "Tables_Definitions"));
        }
    }

    private static void ExportTableData(dynamic db, string tableName, string folder)
    {
        dynamic? rs = null;

        try
        {
            rs = db.OpenRecordset(tableName);
            var filePath = Path.Combine(folder, MakeSafeFileName(tableName) + ".csv");

            using var writer = new StreamWriter(filePath, append: false, new UTF8Encoding(encoderShouldEmitUTF8Identifier: true));

            int fieldCount = rs.Fields.Count;
            for (var i = 0; i < fieldCount; i++)
            {
                if (i > 0)
                {
                    writer.Write(";");
                }

                writer.Write(CsvEscape((string)rs.Fields[i].Name));
            }

            writer.WriteLine();

            while (!rs.EOF)
            {
                for (var i = 0; i < fieldCount; i++)
                {
                    if (i > 0)
                    {
                        writer.Write(";");
                    }

                    object value = rs.Fields[i].Value;
                    writer.Write(CsvEscape(value?.ToString() ?? string.Empty));
                }

                writer.WriteLine();
                rs.MoveNext();
            }
        }
        finally
        {
            try { rs?.Close(); } catch { }
            if (rs is not null)
            {
                Marshal.FinalReleaseComObject(rs);
            }
        }
    }

    private static void ExportTableDefinition(dynamic db, dynamic tdf, string folder)
    {
        string tableName = tdf.Name;
        var filePath = Path.Combine(folder, MakeSafeFileName(tableName) + ".txt");

        using var writer = new StreamWriter(filePath, append: false, Encoding.UTF8);
        writer.WriteLine("TABLE: " + tableName);
        writer.WriteLine(new string('-', 80));
        writer.WriteLine();

        writer.WriteLine("FIELDS:");
        foreach (dynamic fld in tdf.Fields)
        {
            writer.WriteLine($"{fld.Name} | Type={FieldTypeName((int)fld.Type)} | Size={fld.Size} | Required={fld.Required} | Attributes={fld.Attributes}");
        }

        writer.WriteLine();
        writer.WriteLine("INDEXES:");
        foreach (dynamic idx in tdf.Indexes)
        {
            writer.WriteLine($"{idx.Name} | Primary={idx.Primary} | Unique={idx.Unique} | Required={idx.Required}");
        }

        writer.WriteLine();
        writer.WriteLine("RELATIONS:");
        foreach (dynamic rel in db.Relations)
        {
            string relTable = rel.Table;
            string relForeignTable = rel.ForeignTable;
            if (relTable == tableName || relForeignTable == tableName)
            {
                writer.WriteLine($"{rel.Name} | Table={rel.Table} | ForeignTable={rel.ForeignTable} | Attributes={rel.Attributes}");
            }
        }
    }

    private static void ExportLinkedTables(dynamic access, string exportRoot)
    {
        dynamic db = access.CurrentDb();
        var filePath = Path.Combine(exportRoot, "LinkedTables", "LinkedTables.txt");

        using var writer = new StreamWriter(filePath, append: false, Encoding.UTF8);
        foreach (dynamic tdf in db.TableDefs)
        {
            string name = tdf.Name;
            if (!IsUserObjectName(name) || !IsLinkedTable(tdf))
            {
                continue;
            }

            writer.WriteLine("LINKED TABLE: " + name);
            writer.WriteLine("SourceTableName: " + tdf.SourceTableName);
            writer.WriteLine("Connect: " + tdf.Connect);
            writer.WriteLine(new string('-', 80));
        }
    }

    private static bool IsUserObjectName(string name)
        => !name.StartsWith("MSys", StringComparison.OrdinalIgnoreCase)
           && !name.StartsWith("~", StringComparison.OrdinalIgnoreCase);

    private static bool IsLinkedTable(dynamic tdf)
    {
        string connect = tdf.Connect;
        return !string.IsNullOrEmpty(connect);
    }

    private static void ExportVBComponents(dynamic access, string exportRoot)
    {
        dynamic components = access.VBE.ActiveVBProject.VBComponents;

        foreach (dynamic vbComp in components)
        {
            string name = vbComp.Name;
            int type = vbComp.Type;

            switch (type)
            {
                case 1:
                    vbComp.Export(Path.Combine(exportRoot, "Modules", MakeSafeFileName(name) + ".bas"));
                    break;
                case 2:
                    vbComp.Export(Path.Combine(exportRoot, "ClassModules", MakeSafeFileName(name) + ".cls"));
                    break;
                case 100:
                    break;
            }
        }
    }

    private static string MakeSafeFileName(string name)
    {
        foreach (var invalid in Path.GetInvalidFileNameChars())
        {
            name = name.Replace(invalid, '_');
        }

        return name;
    }

    private static string CsvEscape(string value)
    {
        if (value.Contains(';') || value.Contains('"') || value.Contains('\r') || value.Contains('\n'))
        {
            return "\"" + value.Replace("\"", "\"\"", StringComparison.Ordinal) + "\"";
        }

        return value;
    }

    private static string FieldTypeName(int fieldType)
        => fieldType switch
        {
            1 => "Boolean",
            2 => "Byte",
            3 => "Integer",
            4 => "Long",
            5 => "Currency",
            6 => "Single",
            7 => "Double",
            8 => "DateTime",
            10 => "Text",
            11 => "LongBinary",
            12 => "Memo/LongText",
            15 => "GUID",
            20 => "Decimal",
            _ => "Unknown(" + fieldType + ")"
        };
}

internal sealed record AccessExportRunResult(bool Success, string? DatabasePath, string? OutputPath);
