using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading.Tasks;
using Microsoft.Win32;
using System.Text.Json;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;

namespace OfficeToolkit.Views;

public sealed class RemotePage : UserControl
{
    readonly MainWindow _main;
    readonly DataGrid _grid;
    readonly TextBox _filter = new() { Width = 240, Margin = new Thickness(0, 0, 8, 0) };
    readonly TextBlock _count = Ui.Small("");
    List<ComputerInfo> _all = new();

    public RemotePage(MainWindow main)
    {
        _main = main;
        System.Windows.Automation.AutomationProperties.SetName(_filter, "Filtrer les postes");
        _filter.TextChanged += (_, _) => Apply();
        _grid = new DataGrid
        {
            AutoGenerateColumns = false,
            IsReadOnly = true,
            SelectionMode = DataGridSelectionMode.Single,
            HeadersVisibility = DataGridHeadersVisibility.Column,
            GridLinesVisibility = DataGridGridLinesVisibility.Horizontal,
            HorizontalGridLinesBrush = Ui.Line,
            Background = System.Windows.Media.Brushes.White,
            BorderBrush = Ui.Line,
            RowHeight = 32,
            MinHeight = 240,
            CanUserAddRows = false,
        };
        _grid.Columns.Add(new DataGridTextColumn { Header = "Poste", Binding = new Binding(nameof(ComputerInfo.Name)), Width = new DataGridLength(1.2, DataGridLengthUnitType.Star) });
        _grid.Columns.Add(new DataGridTextColumn { Header = "État", Binding = new Binding(nameof(ComputerInfo.State)), Width = new DataGridLength(1, DataGridLengthUnitType.Star) });
        _grid.Columns.Add(new DataGridTextColumn { Header = "Session ouverte", Binding = new Binding(nameof(ComputerInfo.User)), Width = new DataGridLength(1.2, DataGridLengthUnitType.Star) });
        _grid.Columns.Add(new DataGridTextColumn { Header = "Système", Binding = new Binding(nameof(ComputerInfo.Os)), Width = new DataGridLength(1.4, DataGridLengthUnitType.Star) });
        _grid.MouseDoubleClick += async (_, _) => await TargetSelected();

        var load = Ui.Button("Charger les postes du domaine", async () => await LoadAsync(), "Primary");
        var target = Ui.Button("Cibler le poste choisi", async () => await TargetSelected());
        var local = Ui.Button("Revenir à ce poste", async () => await _main.SetComputerAsync(null));
        var diag = Ui.Button("Cibler et analyser", async () => { if (await TargetSelected()) { _main.ShowPage("Diagnostic"); await _main.RefreshSummaryAsync(); } });
        var winrm = Ui.Button("Activer WinRM (PsExec)", async () => await EnableWinRmAsync());

        var root = new DockPanel();
        var top = Ui.Stack(8,
            Ui.H1("Postes distants"),
            Ui.Small("Les actions passent par PowerShell à distance (WinRM) avec votre compte administrateur du domaine. Rien n'apparaît chez l'utilisateur. Les actions « session de l'utilisateur » restent à lancer sur son poste."),
            Ui.Row(new TextBlock { Text = "Filtrer", VerticalAlignment = VerticalAlignment.Center, Margin = new Thickness(0, 0, 8, 0) }, _filter, load, target, diag, local),
            Ui.Row(winrm, Ui.Small("Pour un poste « WinRM fermé » : active PowerShell à distance avec PsExec (Sysinternals), puis vérifie.")),
            _count);
        top.Margin = new Thickness(0, 0, 0, 12);
        DockPanel.SetDock(top, Dock.Top);
        root.Children.Add(top);
        var help = Ui.Card(Ui.Stack(4,
            Ui.H2("Prérequis sur les postes"),
            Ui.Small("WinRM activé par GPO : Configuration ordinateur > Stratégies > Modèles d'administration > Composants Windows > Gestion à distance de Windows > Service WinRM > « Autoriser la gestion à distance du serveur via WinRM », règle de pare-feu « Gestion à distance de Windows » ouverte, service WinRM en démarrage automatique. Ou, poste par poste : bouton « Activer WinRM (PsExec) », ou Enable-PSRemoting -Force en administrateur sur le poste.")),
            margin: new Thickness(0, 12, 0, 0));
        DockPanel.SetDock(help, Dock.Bottom);
        root.Children.Add(help);
        root.Children.Add(_grid);
        Content = root;
    }

    async System.Threading.Tasks.Task LoadAsync()
    {
        var r = await _main.RunEngineAsync("Get-ComputersJson", "Liste des postes du domaine", needsUser: false, forceLocal: true);
        var j = r?.Json.FirstOrDefault(x => MainWindow.Str(x, "Kind") == "computers");
        _all = new();
        if (j is JsonElement e && e.TryGetProperty("Computers", out var arr) && arr.ValueKind == JsonValueKind.Array)
            foreach (var c in arr.EnumerateArray())
                _all.Add(new ComputerInfo
                {
                    Name = MainWindow.Str(c, "Name"),
                    Os = MainWindow.Str(c, "Os"),
                    Online = c.TryGetProperty("Online", out var o) && o.ValueKind == JsonValueKind.True,
                    WinRm = c.TryGetProperty("WinRm", out var w) && w.ValueKind == JsonValueKind.True,
                    User = MainWindow.Str(c, "User"),
                });
        _main.Computers = _all;
        Apply();
    }

    void Apply()
    {
        var f = _filter.Text.Trim();
        var list = string.IsNullOrEmpty(f) ? _all : _all.Where(c => c.Name.Contains(f, StringComparison.OrdinalIgnoreCase) || c.User.Contains(f, StringComparison.OrdinalIgnoreCase)).ToList();
        _grid.ItemsSource = null;
        _grid.ItemsSource = list;
        _count.Text = _all.Count == 0 ? "" : $"{list.Count} poste(s) affiché(s) sur {_all.Count} · {_all.Count(c => c.WinRm)} joignable(s) par WinRM";
    }

    async System.Threading.Tasks.Task<bool> TargetSelected()
    {
        if (_grid.SelectedItem is not ComputerInfo c) { MessageBox.Show(Window.GetWindow(this), "Choisissez un poste dans la liste.", "Office Toolkit"); return false; }
        if (!c.WinRm && MessageBox.Show(Window.GetWindow(this), $"{c.Name} ne répond pas par WinRM. Le cibler quand même ?", "Office Toolkit", MessageBoxButton.YesNo) != MessageBoxResult.Yes) return false;
        await _main.SetComputerAsync(c.Name);
        return true;
    }


    static string ToolsDir => Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "OfficeToolkit", "Tools");
    static string PsExecName => Environment.Is64BitOperatingSystem ? "PsExec64.exe" : "PsExec.exe";

    /// <summary>Vérifie que le fichier est signé par Microsoft (signature Authenticode valide).</summary>
    static async Task<bool> IsSignedByMicrosoftAsync(string file)
    {
        var exe = Path.Combine(Environment.SystemDirectory, "WindowsPowerShell", "v1.0", "powershell.exe");
        var script = $"$s = Get-AuthenticodeSignature -LiteralPath '{file.Replace("'", "''")}'; if ($s.Status -eq 'Valid' -and $s.SignerCertificate.Subject -match 'O=Microsoft Corporation') {{ exit 0 }} else {{ exit 1 }}";
        var psi = new ProcessStartInfo(exe, $"-NoProfile -NonInteractive -Command \"{script}\"") { UseShellExecute = false, CreateNoWindow = true };
        try
        {
            using var p = Process.Start(psi)!;
            await p.WaitForExitAsync();
            return p.ExitCode == 0;
        }
        catch { return false; }
    }

    /// <summary>Renvoie PsExec prêt à l'emploi : déjà présent, ou téléchargé chez Microsoft au premier usage.</summary>
    async Task<string?> GetPsExecAsync()
    {
        var candidates = new List<string>();
        if (!string.IsNullOrEmpty(_main.Settings.PsExecPath)) candidates.Add(_main.Settings.PsExecPath);
        candidates.Add(Path.Combine(ToolsDir, PsExecName));
        foreach (var d in new[] { AppContext.BaseDirectory }.Concat((Environment.GetEnvironmentVariable("PATH") ?? "").Split(';', StringSplitOptions.RemoveEmptyEntries)))
            foreach (var n in new[] { "PsExec64.exe", "PsExec.exe" })
            {
                try { candidates.Add(Path.Combine(d.Trim(), n)); } catch { }
            }
        foreach (var f in candidates.Distinct(StringComparer.OrdinalIgnoreCase))
        {
            if (!File.Exists(f)) continue;
            if (await IsSignedByMicrosoftAsync(f))
            {
                if (!string.Equals(_main.Settings.PsExecPath, f, StringComparison.OrdinalIgnoreCase)) { _main.Settings.PsExecPath = f; _main.Settings.Save(); }
                return f;
            }
            _main.AddLog(LogLevel.Attention, $"{f} n'a pas de signature Microsoft valide : ignoré.");
        }

        var win = Window.GetWindow(this);
        var url = "https://live.sysinternals.com/" + PsExecName;
        var target = Path.Combine(ToolsDir, PsExecName);
        var answer = MessageBox.Show(win,
            $"PsExec n'est pas encore sur ce PC.\n\nLe télécharger maintenant chez Microsoft ?\n{url}\n\nIl sera enregistré dans {ToolsDir}, et sa signature Microsoft vérifiée avant chaque utilisation. Une seule fois : ensuite, il est prêt.\n\nEn l'utilisant, vous acceptez la licence Sysinternals (live.sysinternals.com/Eula.txt).",
            "PsExec", MessageBoxButton.YesNo, MessageBoxImage.Question);
        if (answer != MessageBoxResult.Yes) return null;
        try
        {
            Directory.CreateDirectory(ToolsDir);
            var tmp = target + ".download";
            _main.AddLog(LogLevel.Info, $"Téléchargement de {url}…");
            using (var http = new System.Net.Http.HttpClient { Timeout = TimeSpan.FromMinutes(2) })
            {
                var bytes = await http.GetByteArrayAsync(url);
                await File.WriteAllBytesAsync(tmp, bytes);
            }
            if (!await IsSignedByMicrosoftAsync(tmp))
            {
                File.Delete(tmp);
                _main.AddLog(LogLevel.Erreur, "Le fichier téléchargé n'a pas de signature Microsoft valide : supprimé, rien n'a été lancé.");
                return null;
            }
            File.Move(tmp, target, true);
            _main.Settings.PsExecPath = target;
            _main.Settings.Save();
            _main.AddLog(LogLevel.Ok, $"PsExec prêt : {target} (signature Microsoft vérifiée).");
            return target;
        }
        catch (Exception ex)
        {
            _main.AddLog(LogLevel.Erreur, $"Téléchargement de PsExec impossible : {ex.Message}. Vous pouvez placer PsExec64.exe à côté de OfficeToolkit.exe.");
            return null;
        }
    }

    static async Task<bool> TestWinRmAsync(string computer)
    {
        var exe = Path.Combine(Environment.SystemDirectory, "WindowsPowerShell", "v1.0", "powershell.exe");
        var psi = new ProcessStartInfo(exe, $"-NoProfile -NonInteractive -Command \"try {{ Test-WSMan -ComputerName '{computer}' -ErrorAction Stop | Out-Null; exit 0 }} catch {{ exit 1 }}\"")
        { UseShellExecute = false, CreateNoWindow = true };
        try
        {
            using var p = Process.Start(psi)!;
            await p.WaitForExitAsync();
            return p.ExitCode == 0;
        }
        catch { return false; }
    }

    async Task EnableWinRmAsync()
    {
        var win = Window.GetWindow(this);
        var name = (_grid.SelectedItem as ComputerInfo)?.Name;
        if (string.IsNullOrEmpty(name))
        {
            name = InputDialog.Ask(win, "Activer WinRM", "Nom du poste sur lequel activer WinRM (ex. PC-ACCUEIL-02)", "");
            if (name == null) return;
            name = name.Trim();
        }
        if (!Regex.IsMatch(name, @"^[A-Za-z0-9][A-Za-z0-9.\-]{0,62}$"))
        {
            MessageBox.Show(win, $"Nom de poste invalide : {name}", "Office Toolkit");
            return;
        }
        var psexec = await GetPsExecAsync();
        if (psexec == null) return;
        var msg = $"Activer PowerShell à distance (WinRM) sur {name} ?\n\n" +
                  "PsExec se connecte au partage ADMIN$ du poste avec votre compte, puis lance en SYSTEM :\n" +
                  "  Enable-PSRemoting -Force\n" +
                  "  service WinRM en démarrage automatique\n\n" +
                  "Effet : service WinRM démarré, écoute sur le port 5985, exception de pare-feu ajoutée. Rien n'apparaît chez l'utilisateur.\n" +
                  "Pour revenir en arrière sur le poste : Disable-PSRemoting -Force.\n\n" +
                  "Votre antivirus peut bloquer PsExec : c'est un outil d'administration souvent surveillé.";
        if (MessageBox.Show(win, msg, "Activer WinRM", MessageBoxButton.YesNo, MessageBoxImage.Question, MessageBoxResult.No) != MessageBoxResult.Yes) return;

        var oem = Encoding.GetEncoding(CultureInfo.CurrentCulture.TextInfo.OEMCodePage);
        const string command = "Enable-PSRemoting -Force; Set-Service -Name WinRM -StartupType Automatic; Write-Output ('Service WinRM : ' + (Get-Service WinRM).Status)";
        var args = $"\\\\{name} -accepteula -nobanner -s powershell.exe -NoProfile -NonInteractive -ExecutionPolicy Bypass -Command \"{command}\"";
        var code = await _main.RunProcessAsync($"Activation de WinRM sur {name} (PsExec)", psexec, args, oem);
        if (code == null) return;
        if (code != 0) _main.AddLog(LogLevel.Attention, $"PsExec a terminé avec le code {code}. Causes fréquentes : poste éteint, partage ADMIN$ inaccessible (pare-feu « Partage de fichiers et d'imprimantes »), compte sans droits administrateur sur le poste, PsExec bloqué par l'antivirus, réseau du poste en profil Public.");

        _main.AddLog(LogLevel.Info, $"Vérification de WinRM sur {name}…");
        var ok = await TestWinRmAsync(name);
        _main.AddLog(ok ? LogLevel.Ok : LogLevel.Erreur, ok ? $"{name} répond par WinRM : il peut être ciblé." : $"{name} ne répond toujours pas par WinRM.");
        _main.Runs.Add(new ActionRun { Time = DateTime.Now, Title = "Activation de WinRM (PsExec)", Target = name, Status = ok ? "OK" : "Erreur", Details = ok ? "WinRM actif" : $"Code PsExec {code}" });
        var item = _all.FirstOrDefault(c => c.Name.Equals(name, StringComparison.OrdinalIgnoreCase));
        if (item != null) { item.WinRm = ok; if (ok) item.Online = true; Apply(); }
    }
}
