internal sealed class ProcessStepBar
{
    private const int DotCount = 11;
    private readonly bool _singleLineMode = !Console.IsOutputRedirected;
    private readonly object _sync = new();
    private int _dotIndex;
    private int _lastRenderLength;
    private string _currentLabel = string.Empty;
    private string _currentSuffix = string.Empty;
    private System.Threading.Timer? _timer;

    public void Section(string title)
    {
        FlushLine();
        Console.WriteLine(title);
    }

    public void StartAction(string label)
    {
        lock (_sync)
        {
            _currentLabel = label;
            _currentSuffix = string.Empty;
            _dotIndex = 0;
            _timer?.Dispose();
            _timer = new System.Threading.Timer(_ => Tick(), null, 0, 120);
        }
    }

    public void UpdateActionSuffix(string suffix)
    {
        lock (_sync)
        {
            _currentSuffix = string.IsNullOrWhiteSpace(suffix) ? string.Empty : " " + suffix.Trim();
        }
    }

    public void CompleteAction(string status = "ok")
    {
        lock (_sync)
        {
            _timer?.Dispose();
            _timer = null;
            var finalLine = $"{_currentLabel} {new string('.', DotCount)} {status}";
            WriteLine(finalLine, forceNewLine: true);
            _currentLabel = string.Empty;
            _currentSuffix = string.Empty;
            _lastRenderLength = 0;
        }
    }

    public void SkipAction(string label, string reason = "uebersprungen")
    {
        FlushLine();
        Console.WriteLine($"{label} {new string('.', DotCount)} {reason}");
    }

    public void FlushLine()
    {
        lock (_sync)
        {
            if (_singleLineMode && _lastRenderLength > 0)
            {
                Console.WriteLine();
                _lastRenderLength = 0;
            }
        }
    }

    private void Tick()
    {
        lock (_sync)
        {
            if (string.IsNullOrWhiteSpace(_currentLabel))
            {
                return;
            }

            _dotIndex = (_dotIndex % DotCount) + 1;
            var dots = new string('.', _dotIndex).PadRight(DotCount, ' ');
            var line = $"{_currentLabel} {dots}{_currentSuffix}";
            WriteLine(line, forceNewLine: false);
        }
    }

    private void WriteLine(string line, bool forceNewLine)
    {
        if (_singleLineMode)
        {
            var padding = _lastRenderLength > line.Length
                ? new string(' ', _lastRenderLength - line.Length)
                : string.Empty;

            Console.Write("\r" + line + padding);
            _lastRenderLength = line.Length;
            if (forceNewLine)
            {
                Console.WriteLine();
            }
        }
        else
        {
            Console.WriteLine(line);
        }
    }
}
