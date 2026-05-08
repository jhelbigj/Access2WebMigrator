internal static class AppLog
{
    private static bool _debugEnabled;

    public static void SetDebugEnabled(bool debugEnabled)
    {
        _debugEnabled = debugEnabled;
    }

    public static void Info(string message)
    {
        if (!_debugEnabled)
        {
            return;
        }

        Console.WriteLine($"[{DateTime.Now:HH:mm:ss}] INFO  {message}");
    }

    public static void Error(string message, Exception exception)
    {
        Console.Error.WriteLine($"[{DateTime.Now:HH:mm:ss}] ERROR {message}");
        Console.Error.WriteLine(exception);
    }

    public static void Error(string message)
    {
        Console.Error.WriteLine($"[{DateTime.Now:HH:mm:ss}] ERROR {message}");
    }
}
