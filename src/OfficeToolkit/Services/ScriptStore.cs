using System;
using System.IO;
using System.Reflection;

namespace OfficeToolkit.Services;

/// <summary>Extrait les scripts PowerShell embarqués dans l'exécutable.</summary>
public static class ScriptStore
{
    static readonly string[] Names = { "Runner.ps1", "OfficeToolkit.Core.ps1", "Remove-OfficeComplete.ps1" };
    static string? _dir;

    public static string Directory
    {
        get
        {
            if (_dir != null) return _dir;
            var version = Assembly.GetExecutingAssembly().GetName().Version?.ToString() ?? "0";
            var dir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                "OfficeToolkit", "Scripts", version);
            System.IO.Directory.CreateDirectory(dir);
            var asm = Assembly.GetExecutingAssembly();
            foreach (var name in Names)
            {
                using var src = asm.GetManifestResourceStream("Scripts." + name)
                    ?? throw new InvalidOperationException($"Script embarqué introuvable : {name}");
                // Réécrit à chaque lancement : les scripts restent ceux de cette version de l'application.
                using var dst = File.Create(Path.Combine(dir, name));
                src.CopyTo(dst);
            }
            _dir = dir;
            return dir;
        }
    }

    public static string PathOf(string name) => Path.Combine(Directory, name);
}
