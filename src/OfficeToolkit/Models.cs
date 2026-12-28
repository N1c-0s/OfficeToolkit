using System;
using System.Collections.Generic;
using System.IO;
using System.Text.Json;

namespace OfficeToolkit;

public enum LogLevel { Info, Ok, Attention, Erreur }

public sealed record LogEntry(DateTime Time, LogLevel Level, string Message)
{
    public string TimeText => Time.ToString("HH:mm:ss");
    public string LevelText => Level switch
    {
        LogLevel.Ok => "OK",
        LogLevel.Attention => "ATTENTION",
        LogLevel.Erreur => "ERREUR",
        _ => "INFO",
    };
}

[Flags]
public enum ActionFlags
{
    None = 0,
    /// <summary>Demande des droits administrateur sur le poste ciblé.</summary>
    Admin = 1,
    /// <summary>Doit tourner dans la session Windows de l'utilisateur (pas à distance).</summary>
    Session = 2,
    /// <summary>Action Microsoft 365 / Exchange Online : toujours lancée depuis ce poste.</summary>
    Cloud = 4,
    /// <summary>Demande un utilisateur cible (profil Windows).</summary>
    NeedsUser = 8,
}

public sealed class InputDef
{
    public InputDef(string label, string key, string? defaultValue = null, bool optional = false)
    {
        Label = label; Key = key; Default = defaultValue; Optional = optional;
    }
    public string Label { get; }
    /// <summary>Clé de réglage mémorisé (AdminUpn, VoltnServer…) ou vide.</summary>
    public string Key { get; }
    public string? Default { get; }
    public bool Optional { get; }
}

public sealed class ActionDef
{
    public required string Id { get; init; }
    public required string Section { get; init; }
    public required string Title { get; init; }
    public required string Description { get; init; }
    /// <summary>Fonction du moteur PowerShell, ou null pour une commande locale.</summary>
    public string? Engine { get; init; }
    public Dictionary<string, object>? Args { get; init; }
    public string? Confirm { get; init; }
    public ActionFlags Flags { get; init; }
    public InputDef[] Inputs { get; init; } = Array.Empty<InputDef>();
    public bool AllowDelete { get; init; }
    /// <summary>Commande locale (fichier ou URL) quand Engine est null.</summary>
    public string? LocalFile { get; init; }
    public string? LocalArgs { get; init; }

    public bool Has(ActionFlags f) => (Flags & f) == f;
}

public sealed class ProfileInfo
{
    public string Name { get; set; } = "";
    public string Sid { get; set; } = "";
    public string Path { get; set; } = "";
    public bool Loaded { get; set; }
    public string Display => $"{Name}  ({(Loaded ? "session ouverte" : "session fermée")})";
    public override string ToString() => Display;
}

public sealed class ComputerInfo
{
    public string Name { get; set; } = "";
    public string Os { get; set; } = "";
    public bool Online { get; set; }
    public bool WinRm { get; set; }
    public string User { get; set; } = "";
    public string State => !Online ? "Hors ligne" : WinRm ? "En ligne" : "En ligne, WinRM fermé";
}

public sealed class ActionRun
{
    public DateTime Time { get; init; }
    public string Title { get; init; } = "";
    public string Target { get; init; } = "";
    public string Status { get; init; } = "";
    public string Details { get; init; } = "";
    public string TimeText => Time.ToString("HH:mm");
}

public sealed class AppSettings
{
    public string AdminUpn { get; set; } = "";
    public string VoltnServer { get; set; } = "";
    public string VoltnLetter { get; set; } = "";
    public string Technician { get; set; } = Environment.UserName;
    public string OdtSetupPath { get; set; } = "";
    public string LockFolder { get; set; } = "";
    public string PsExecPath { get; set; } = "";
    public List<string> RecentComputers { get; set; } = new();

    static string FilePath => System.IO.Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "OfficeToolkit", "settings.json");

    public static AppSettings Load()
    {
        try
        {
            if (File.Exists(FilePath))
                return JsonSerializer.Deserialize<AppSettings>(File.ReadAllText(FilePath)) ?? new AppSettings();
        }
        catch { }
        return new AppSettings();
    }

    public void Save()
    {
        try
        {
            Directory.CreateDirectory(System.IO.Path.GetDirectoryName(FilePath)!);
            File.WriteAllText(FilePath, JsonSerializer.Serialize(this, new JsonSerializerOptions { WriteIndented = true }));
        }
        catch { }
    }

    public string Get(string key) => key switch
    {
        "AdminUpn" => AdminUpn,
        "VoltnServer" => VoltnServer,
        "VoltnLetter" => VoltnLetter,
        "LockFolder" => LockFolder,
        _ => "",
    };

    public void Set(string key, string value)
    {
        switch (key)
        {
            case "AdminUpn": AdminUpn = value; break;
            case "VoltnServer": VoltnServer = value; break;
            case "VoltnLetter": VoltnLetter = value; break;
            case "LockFolder": LockFolder = value; break;
        }
    }
}
