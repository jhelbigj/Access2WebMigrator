using System.Net.Sockets;
using Microsoft.Data.SqlClient;
using Oracle.ManagedDataAccess.Client;

internal static class ConnectionChecker
{
    public static async Task<int> RunAsync()
    {
        DbContextSettings settings;
        try
        {
            settings = await DbContextSettings.LoadAsync();
        }
        catch (Exception exception)
        {
            AppLog.Error("Konfiguration konnte nicht geladen werden.", exception);
            return 1;
        }

        AppLog.Info($"Pruefe Verbindung fuer Provider={settings.Provider}.");
        return settings.Provider switch
        {
            DataProvider.SqlServer => await CheckSqlServerAsync(settings),
            DataProvider.Oracle => await CheckOracleAsync(settings),
            _ => 1
        };
    }

    private static async Task<int> CheckSqlServerAsync(DbContextSettings settings)
    {
        var builder = new SqlConnectionStringBuilder(settings.ConnectionString);
        AppLog.Info($"DataSource={builder.DataSource}, InitialCatalog={builder.InitialCatalog}");

        if (TryExtractHostAndPort(builder.DataSource, out var host, out var port))
        {
            try
            {
                using var tcpClient = new TcpClient();
                using var cts = new CancellationTokenSource(TimeSpan.FromSeconds(5));
                await tcpClient.ConnectAsync(host, port, cts.Token);
                AppLog.Info($"TCP-Check erfolgreich: {host}:{port}");
            }
            catch (Exception exception)
            {
                AppLog.Error($"TCP-Check fehlgeschlagen: {host}:{port}", exception);
                return 1;
            }
        }
        else
        {
            AppLog.Info("TCP-Check uebersprungen (DataSource nicht als host:port interpretierbar).");
        }

        try
        {
            await using var connection = new SqlConnection(settings.ConnectionString);
            await connection.OpenAsync();
            AppLog.Info($"SQL-Verbindung erfolgreich. ServerVersion={connection.ServerVersion}");
            return 0;
        }
        catch (Exception exception)
        {
            AppLog.Error("SQL-Verbindung fehlgeschlagen.", exception);
            return 1;
        }
    }

    private static async Task<int> CheckOracleAsync(DbContextSettings settings)
    {
        try
        {
            await using var connection = new OracleConnection(settings.ConnectionString);
            await connection.OpenAsync();
            AppLog.Info($"Oracle-Verbindung erfolgreich. ServerVersion={connection.ServerVersion}");
            return 0;
        }
        catch (Exception exception)
        {
            AppLog.Error("Oracle-Verbindung fehlgeschlagen.", exception);
            return 1;
        }
    }

    private static bool TryExtractHostAndPort(string dataSource, out string host, out int port)
    {
        host = string.Empty;
        port = 1433;
        if (string.IsNullOrWhiteSpace(dataSource))
        {
            return false;
        }

        var normalized = dataSource.Trim();
        if (normalized.StartsWith("tcp:", StringComparison.OrdinalIgnoreCase))
        {
            normalized = normalized[4..];
        }

        if (normalized.Contains('\\'))
        {
            return false;
        }

        var parts = normalized.Split(',', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries);
        if (parts.Length == 0)
        {
            return false;
        }

        host = parts[0];
        if (parts.Length == 1)
        {
            return true;
        }

        if (int.TryParse(parts[1], out var parsedPort))
        {
            port = parsedPort;
            return true;
        }

        return false;
    }
}
