using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.Json;
using System.Threading;
using System.Threading.Tasks;

namespace OfficeToolkit.Services;

public sealed class RunRequest
{
    public required string Action { get; init; }
    public string? Computer { get; init; }
    public string? Sid { get; init; }
    public IList<string> Inputs { get; init; } = new List<string>();
    public IDictionary<string, object>? Args { get; init; }
    public bool AllowDelete { get; init; }
}

public sealed class RunResult
{
    public List<LogEntry> Entries { get; } = new();
    public List<JsonElement> Json { get; } = new();
    public bool Cancelled { get; set; }
    public int ExitCode { get; set; }
    public LogLevel Worst => Entries.Count == 0 ? LogLevel.Info : Entries.Max(e => e.Level);
}

/// <summary>Lance Runner.ps1 dans Windows PowerShell 5.1 et lit ses lignes « OTK|NIVEAU|texte ».</summary>
public static class PowerShellRunner
{
    static string PowerShellExe => Path.Combine(Environment.SystemDirectory, "WindowsPowerShell", "v1.0", "powershell.exe");

    static string Quote(string s) => "\"" + s.Replace("\"", "\\\"") + "\"";
    static string B64(string s) => Convert.ToBase64String(Encoding.UTF8.GetBytes(s));

    public static async Task<RunResult> RunAsync(RunRequest req, Action<LogEntry> onLog, CancellationToken ct)
    {
        var result = new RunResult();
        var args = new StringBuilder();
        args.Append("-NoProfile -ExecutionPolicy Bypass -File ").Append(Quote(ScriptStore.PathOf("Runner.ps1")));
        args.Append(" -Action ").Append(Quote(req.Action));
        if (!string.IsNullOrWhiteSpace(req.Computer)) args.Append(" -Computer ").Append(Quote(req.Computer!));
        if (!string.IsNullOrWhiteSpace(req.Sid)) args.Append(" -Sid ").Append(Quote(req.Sid!));
        if (req.Inputs.Count > 0) args.Append(" -InputsB64 ").Append(B64(JsonSerializer.Serialize(req.Inputs)));
        if (req.Args is { Count: > 0 }) args.Append(" -ArgsB64 ").Append(B64(JsonSerializer.Serialize(req.Args)));
        if (req.AllowDelete) args.Append(" -AllowDelete");

        var psi = new ProcessStartInfo(PowerShellExe, args.ToString())
        {
            UseShellExecute = false,
            RedirectStandardOutput = true,
            RedirectStandardError = true,
            CreateNoWindow = true,
            StandardOutputEncoding = Encoding.UTF8,
            StandardErrorEncoding = Encoding.UTF8,
            WorkingDirectory = ScriptStore.Directory,
        };

        using var p = new Process { StartInfo = psi };
        void Add(LogLevel level, string text)
        {
            var e = new LogEntry(DateTime.Now, level, text);
            lock (result) result.Entries.Add(e);
            onLog(e);
        }

        p.OutputDataReceived += (_, e) =>
        {
            if (e.Data == null) return;
            var line = e.Data.TrimEnd();
            if (line.Length == 0) return;
            if (!line.StartsWith("OTK|", StringComparison.Ordinal)) { Add(LogLevel.Info, line); return; }
            var parts = line.Split('|', 3);
            var kind = parts.Length > 1 ? parts[1] : "";
            var text = parts.Length > 2 ? parts[2] : "";
            switch (kind)
            {
                case "JSON":
                    try { using var doc = JsonDocument.Parse(text); lock (result) result.Json.Add(doc.RootElement.Clone()); }
                    catch (JsonException) { Add(LogLevel.Attention, "Réponse illisible du script."); }
                    break;
                case "END": break;
                case "OK": Add(LogLevel.Ok, text); break;
                case "ATTENTION": Add(LogLevel.Attention, text); break;
                case "ERREUR": Add(LogLevel.Erreur, text); break;
                default: Add(LogLevel.Info, text); break;
            }
        };
        p.ErrorDataReceived += (_, e) =>
        {
            if (!string.IsNullOrWhiteSpace(e.Data)) Add(LogLevel.Erreur, e.Data.Trim());
        };

        try
        {
            p.Start();
        }
        catch (Exception ex)
        {
            Add(LogLevel.Erreur, "Impossible de lancer PowerShell : " + ex.Message);
            result.ExitCode = -1;
            return result;
        }
        p.BeginOutputReadLine();
        p.BeginErrorReadLine();
        using (ct.Register(() =>
        {
            try { if (!p.HasExited) { p.Kill(true); result.Cancelled = true; } } catch { }
        }))
        {
            await p.WaitForExitAsync().ConfigureAwait(false);
        }
        p.WaitForExit();
        result.ExitCode = p.ExitCode;
        if (result.Cancelled) Add(LogLevel.Attention, "Action arrêtée.");
        return result;
    }
}
