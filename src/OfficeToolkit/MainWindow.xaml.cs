using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Diagnostics;
using System.Linq;
using System.Reflection;
using System.Security.Principal;
using System.Text;
using System.Text.Json;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using OfficeToolkit.Services;
using OfficeToolkit.Views;

namespace OfficeToolkit;

public partial class MainWindow : Window
{
    public const string LocalLabel = "Ce poste";

    public AppSettings Settings { get; } = AppSettings.Load();
    public ObservableCollection<LogEntry> Log { get; } = new();
    public List<ActionRun> Runs { get; } = new();
    public ObservableCollection<ProfileInfo> Profiles { get; } = new();
    public List<ComputerInfo> Computers { get; set; } = new();
    public JsonElement? LastSummary { get; private set; }
    public List<string> LastFindings { get; set; } = new();

    /// <summary>null = ce poste.</summary>
    public string? Computer { get; private set; }
    public ProfileInfo? Profile => ProfileBox.SelectedItem as ProfileInfo;
    public string ComputerLabel => Computer ?? Environment.MachineName;
    public bool IsBusy => _cts != null;
    public static bool IsAdmin { get; } = new WindowsPrincipal(WindowsIdentity.GetCurrent()).IsInRole(WindowsBuiltInRole.Administrator);

    public event Action? TargetChanged;
    public event Action? SummaryChanged;

    CancellationTokenSource? _cts;
    readonly Dictionary<string, Func<UserControl>> _pages = new();
    readonly Dictionary<string, UserControl> _built = new();

    static readonly string[] NavOrder =
    {
        ActionCatalog.Diagnostic, ActionCatalog.Outlook, ActionCatalog.Connexion, ActionCatalog.Installation,
        ActionCatalog.Teams, ActionCatalog.WebDav, ActionCatalog.Comptes, "-",
        "Postes distants", "Déploiement Office", "Rapports", ActionCatalog.Sauvegardes,
    };

    public MainWindow()
    {
        InitializeComponent();
        var v = Assembly.GetExecutingAssembly().GetName().Version;
        VersionText.Text = $"Version {v?.Major}.{v?.Minor}.{v?.Build}";
        Title = $"Office Toolkit {v?.Major}.{v?.Minor}";
        LogList.ItemsSource = Log;
        ProfileBox.ItemsSource = Profiles;
        AdminText.Text = IsAdmin ? $"Administrateur : oui ({Environment.UserName})" : $"Administrateur : non ({Environment.UserName})";
        AdminText.Foreground = IsAdmin ? System.Windows.Media.Brushes.DarkGreen : System.Windows.Media.Brushes.DarkOrange;
        ElevateButton.Visibility = IsAdmin ? Visibility.Collapsed : Visibility.Visible;

        ComputerBox.Items.Add(LocalLabel);
        foreach (var c in Settings.RecentComputers) ComputerBox.Items.Add(c);
        ComputerBox.Text = LocalLabel;

        _pages[ActionCatalog.Diagnostic] = () => new DiagnosticPage(this);
        foreach (var s in new[] { ActionCatalog.Outlook, ActionCatalog.Connexion, ActionCatalog.Installation, ActionCatalog.Teams, ActionCatalog.WebDav, ActionCatalog.Comptes, ActionCatalog.Sauvegardes })
            _pages[s] = () => new ActionsPage(this, s);
        _pages["Postes distants"] = () => new RemotePage(this);
        _pages["Déploiement Office"] = () => new OdtPage(this);
        _pages["Rapports"] = () => new ReportPage(this);

        foreach (var n in NavOrder)
        {
            if (n == "-") Nav.Items.Add(new ListBoxItem { IsEnabled = false, Focusable = false });
            else Nav.Items.Add(new ListBoxItem { Content = n, Tag = n });
        }
        Loaded += async (_, _) =>
        {
            Nav.SelectedIndex = 0;
            AddLog(LogLevel.Info, $"Office Toolkit démarré par {Environment.UserName} sur {Environment.MachineName}.");
            await LoadProfilesAsync();
        };
    }

    // ------------------------------------------------------------------ Navigation
    void Nav_SelectionChanged(object sender, SelectionChangedEventArgs e)
    {
        if (Nav.SelectedItem is ListBoxItem { Tag: string key }) ShowPage(key);
    }

    public void ShowPage(string key)
    {
        if (!_built.TryGetValue(key, out var page))
        {
            page = _pages[key]();
            _built[key] = page;
        }
        Page.Content = page;
        foreach (var item in Nav.Items.OfType<ListBoxItem>())
            if (Equals(item.Tag, key) && !item.IsSelected) item.IsSelected = true;
    }

    // ------------------------------------------------------------------ Journal
    public void AddLog(LogLevel level, string message) => AddLog(new LogEntry(DateTime.Now, level, message));

    public void AddLog(LogEntry e)
    {
        if (!Dispatcher.CheckAccess()) { Dispatcher.BeginInvoke(() => AddLog(e)); return; }
        Log.Add(e);
        if (Log.Count > 5000) Log.RemoveAt(0);
        LogList.ScrollIntoView(e);
    }

    void CopyLog_Click(object sender, RoutedEventArgs e)
    {
        var sb = new StringBuilder();
        foreach (var l in Log) sb.AppendLine($"{l.TimeText} [{l.LevelText}] {l.Message}");
        try { Clipboard.SetText(sb.ToString()); } catch { }
    }

    void ClearLog_Click(object sender, RoutedEventArgs e) => Log.Clear();
    void Cancel_Click(object sender, RoutedEventArgs e) => _cts?.Cancel();

    // ------------------------------------------------------------------ Cible
    void ComputerBox_KeyDown(object sender, KeyEventArgs e)
    {
        if (e.Key == Key.Enter) Target_Click(sender, e);
    }

    async void Target_Click(object sender, RoutedEventArgs e)
    {
        var text = (ComputerBox.Text ?? "").Trim();
        await SetComputerAsync(string.IsNullOrEmpty(text) || text == LocalLabel || text.Equals(Environment.MachineName, StringComparison.OrdinalIgnoreCase) ? null : text);
    }

    public async Task SetComputerAsync(string? name)
    {
        Computer = name;
        ComputerBox.Text = name ?? LocalLabel;
        if (name != null && !Settings.RecentComputers.Contains(name, StringComparer.OrdinalIgnoreCase))
        {
            Settings.RecentComputers.Insert(0, name);
            if (Settings.RecentComputers.Count > 15) Settings.RecentComputers.RemoveAt(15);
            Settings.Save();
            ComputerBox.Items.Add(name);
        }
        LastSummary = null;
        SummaryChanged?.Invoke();
        await LoadProfilesAsync();
    }

    async void RefreshProfiles_Click(object sender, RoutedEventArgs e) => await LoadProfilesAsync();

    void ProfileBox_SelectionChanged(object sender, SelectionChangedEventArgs e)
    {
        UpdateTargetState();
        TargetChanged?.Invoke();
    }

    void UpdateTargetState()
    {
        var where = Computer == null ? $"{Environment.MachineName} (local)" : $"{Computer} (distant)";
        TargetState.Text = Profile == null ? where : $"{where} · {Profile.Sid}";
    }

    public async Task LoadProfilesAsync()
    {
        if (IsBusy) return;
        TargetState.Text = "Lecture des profils…";
        var r = await RunEngineAsync("Get-ProfilesJson", title: null, needsUser: false, quiet: true);
        Profiles.Clear();
        var json = r?.Json.FirstOrDefault(j => Str(j, "Kind") == "profiles");
        if (json is JsonElement j0)
        {
            var interactive = Str(j0, "Interactive");
            if (j0.TryGetProperty("Profiles", out var arr) && arr.ValueKind == JsonValueKind.Array)
                foreach (var p in arr.EnumerateArray())
                    Profiles.Add(new ProfileInfo { Name = Str(p, "Name"), Sid = Str(p, "Sid"), Path = Str(p, "Path"), Loaded = p.TryGetProperty("Loaded", out var l) && l.ValueKind == JsonValueKind.True });
            ProfileBox.SelectedItem = Profiles.FirstOrDefault(p => p.Sid == interactive)
                ?? Profiles.FirstOrDefault(p => p.Sid == WindowsIdentity.GetCurrent().User?.Value)
                ?? Profiles.FirstOrDefault();
        }
        if (Profiles.Count == 0) AddLog(LogLevel.Attention, $"Aucun profil utilisateur lu sur {ComputerLabel}.");
        UpdateTargetState();
        TargetChanged?.Invoke();
    }

    public async Task RefreshSummaryAsync()
    {
        var r = await RunEngineAsync("Get-SummaryJson", title: null, needsUser: false, quiet: true);
        var json = r?.Json.FirstOrDefault(j => Str(j, "Kind") == "summary");
        if (json is JsonElement j0)
        {
            LastSummary = j0;
            Runs.Add(new ActionRun { Time = DateTime.Now, Title = "Diagnostic", Target = TargetText(), Status = "OK" });
        }
        SummaryChanged?.Invoke();
    }

    public string TargetText() => Profile == null ? ComputerLabel : $"{ComputerLabel} / {Profile.Name}";

    public static string Str(JsonElement e, string name) =>
        e.ValueKind == JsonValueKind.Object && e.TryGetProperty(name, out var v) && v.ValueKind != JsonValueKind.Null
            ? (v.ValueKind == JsonValueKind.String ? v.GetString() ?? "" : v.ToString())
            : "";

    // ------------------------------------------------------------------ Exécution
    public async Task<RunResult?> RunEngineAsync(string action, string? title, bool needsUser,
        IDictionary<string, object>? args = null, IList<string>? inputs = null, bool allowDelete = false,
        bool quiet = false, bool forceLocal = false)
    {
        if (IsBusy) { MessageBox.Show(this, "Une action est déjà en cours.", "Office Toolkit"); return null; }
        if (needsUser && Profile == null) { MessageBox.Show(this, "Choisissez d'abord l'utilisateur à dépanner.", "Office Toolkit"); return null; }
        _cts = new CancellationTokenSource();
        CancelButton.IsEnabled = true;
        BusyText.Text = (title ?? "Lecture") + " en cours…";
        Mouse.OverrideCursor = quiet ? null : Cursors.AppStarting;
        var req = new RunRequest
        {
            Action = action,
            Computer = forceLocal ? null : Computer,
            Sid = forceLocal ? null : Profile?.Sid,
            Inputs = inputs ?? new List<string>(),
            Args = args,
            AllowDelete = allowDelete,
        };
        if (title != null) AddLog(LogLevel.Info, $"▶ {title} — {(forceLocal ? Environment.MachineName : TargetText())}");
        RunResult? result = null;
        try
        {
            result = await PowerShellRunner.RunAsync(req, e => { if (!quiet || e.Level >= LogLevel.Attention) AddLog(e); }, _cts.Token);
        }
        catch (Exception ex)
        {
            AddLog(LogLevel.Erreur, ex.Message);
        }
        finally
        {
            _cts.Dispose();
            _cts = null;
            CancelButton.IsEnabled = false;
            BusyText.Text = "";
            Mouse.OverrideCursor = null;
        }
        if (title != null && result != null)
        {
            var status = result.Cancelled ? "Arrêtée" : result.Worst switch { LogLevel.Erreur => "Erreur", LogLevel.Attention => "Attention", _ => "OK" };
            var detail = result.Entries.LastOrDefault(x => x.Level == LogLevel.Ok || x.Level == LogLevel.Erreur)?.Message ?? "";
            Runs.Add(new ActionRun { Time = DateTime.Now, Title = title, Target = forceLocal ? Environment.MachineName : TargetText(), Status = status, Details = detail });
        }
        return result;
    }

    /// <summary>
    /// Ouvre le panneau Courrier d'Outlook. « control mlcfg32.cpl » échoue souvent avec Office 32 bits
    /// sur Windows 64 bits : on lance l'applet MLCFG32.CPL d'Office avec le rundll32 de la même architecture.
    /// </summary>
    void OpenMailApplet()
    {
        var pf86 = Environment.GetFolderPath(Environment.SpecialFolder.ProgramFilesX86);
        var pf = Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles);
        var candidates = new[]
        {
            (System.IO.Path.Combine(pf86, @"Microsoft Office\root\Office16\MLCFG32.CPL"), true),
            (System.IO.Path.Combine(pf, @"Microsoft Office\root\Office16\MLCFG32.CPL"), false),
            (System.IO.Path.Combine(pf86, @"Microsoft Office\Office16\MLCFG32.CPL"), true),
            (System.IO.Path.Combine(pf, @"Microsoft Office\Office16\MLCFG32.CPL"), false),
            (System.IO.Path.Combine(pf86, @"Microsoft Office\Office15\MLCFG32.CPL"), true),
            (System.IO.Path.Combine(pf, @"Microsoft Office\Office15\MLCFG32.CPL"), false),
        };
        foreach (var (cpl, x86) in candidates)
        {
            if (!System.IO.File.Exists(cpl)) continue;
            var sysDir = x86 && Environment.Is64BitOperatingSystem
                ? Environment.GetFolderPath(Environment.SpecialFolder.SystemX86)
                : Environment.SystemDirectory;
            var rundll = System.IO.Path.Combine(sysDir, "rundll32.exe");
            try
            {
                Process.Start(new ProcessStartInfo(rundll, $"shell32.dll,Control_RunDLL \"{cpl}\"") { UseShellExecute = false });
                AddLog(LogLevel.Ok, $"Panneau Courrier ouvert ({(x86 ? "Office 32 bits" : "Office 64 bits")}) pour le compte {Environment.UserName}.");
                if (Computer != null) AddLog(LogLevel.Attention, "Le panneau Courrier s'ouvre sur ce poste, pas sur le poste distant ciblé.");
                return;
            }
            catch (Exception ex) { AddLog(LogLevel.Erreur, $"Panneau Courrier : {ex.Message}"); return; }
        }
        try
        {
            Process.Start(new ProcessStartInfo("control.exe", "mlcfg32.cpl") { UseShellExecute = true });
            AddLog(LogLevel.Attention, "MLCFG32.CPL introuvable dans les dossiers Office : tentative avec « control mlcfg32.cpl ».");
        }
        catch (Exception ex) { AddLog(LogLevel.Erreur, $"Panneau Courrier : {ex.Message}"); }
    }

    /// <summary>Lance un programme local (PsExec…) en affichant sa sortie dans le journal.</summary>
    public async Task<int?> RunProcessAsync(string title, string file, string arguments, Encoding encoding)
    {
        if (IsBusy) { MessageBox.Show(this, "Une action est déjà en cours.", "Office Toolkit"); return null; }
        _cts = new CancellationTokenSource();
        CancelButton.IsEnabled = true;
        BusyText.Text = title + " en cours…";
        AddLog(LogLevel.Info, $"▶ {title}");
        int? code = null;
        try
        {
            var psi = new ProcessStartInfo(file, arguments)
            {
                UseShellExecute = false, CreateNoWindow = true,
                RedirectStandardOutput = true, RedirectStandardError = true,
                StandardOutputEncoding = encoding, StandardErrorEncoding = encoding,
            };
            using var p = new Process { StartInfo = psi };
            void Line(string? t, bool err)
            {
                if (string.IsNullOrWhiteSpace(t)) return;
                t = t.Trim();
                var level = err && t.Contains("error", StringComparison.OrdinalIgnoreCase) ? LogLevel.Erreur : LogLevel.Info;
                AddLog(level, t);
            }
            p.OutputDataReceived += (_, e) => Line(e.Data, false);
            p.ErrorDataReceived += (_, e) => Line(e.Data, true);
            p.Start();
            p.BeginOutputReadLine();
            p.BeginErrorReadLine();
            using (_cts.Token.Register(() => { try { if (!p.HasExited) p.Kill(true); } catch { } }))
                await p.WaitForExitAsync();
            p.WaitForExit();
            code = p.ExitCode;
        }
        catch (Exception ex)
        {
            AddLog(LogLevel.Erreur, $"{title} : {ex.Message}");
        }
        finally
        {
            _cts.Dispose();
            _cts = null;
            CancelButton.IsEnabled = false;
            BusyText.Text = "";
        }
        return code;
    }

    /// <summary>Lance une action du catalogue : vérifications, questions, confirmation, exécution.</summary>
    public async Task RunActionAsync(ActionDef a)
    {
        if (a.Engine == null)
        {
            if (a.LocalFile == "mlcfg32") { OpenMailApplet(); return; }
            if (a.LocalFile == "wizard-outlook") { new OutlookWizard(this).ShowDialog(); return; }
            try { Process.Start(new ProcessStartInfo(a.LocalFile!, a.LocalArgs ?? "") { UseShellExecute = true }); }
            catch (Exception ex) { AddLog(LogLevel.Erreur, $"{a.Title} : {ex.Message}"); }
            return;
        }
        var cloud = a.Has(ActionFlags.Cloud);
        if (!cloud && Computer != null && a.Has(ActionFlags.Session))
        {
            MessageBox.Show(this, $"« {a.Title} » doit être lancé dans la session Windows de l'utilisateur, sur son poste.\n\nOuvrez Office Toolkit sur {Computer}, dans sa session.", "Office Toolkit", MessageBoxButton.OK, MessageBoxImage.Information);
            return;
        }
        if (!cloud && Computer == null && a.Has(ActionFlags.Session) && Profile != null && Profile.Sid != WindowsIdentity.GetCurrent().User?.Value)
        {
            MessageBox.Show(this, $"« {a.Title} » s'applique à la session qui exécute l'outil ({Environment.UserName}), pas à {Profile.Name}.\n\nLancez Office Toolkit sans élévation dans la session de {Profile.Name}.", "Office Toolkit", MessageBoxButton.OK, MessageBoxImage.Information);
            return;
        }
        if (!cloud && Computer == null && a.Has(ActionFlags.Admin) && !IsAdmin)
        {
            if (MessageBox.Show(this, $"« {a.Title} » demande des droits administrateur.\n\nRelancer Office Toolkit en administrateur ?", "Office Toolkit", MessageBoxButton.YesNo, MessageBoxImage.Question) == MessageBoxResult.Yes)
                Elevate();
            return;
        }
        var inputs = new List<string>();
        foreach (var def in a.Inputs)
        {
            var initial = !string.IsNullOrEmpty(def.Key) ? Settings.Get(def.Key) : "";
            if (string.IsNullOrEmpty(initial)) initial = def.Default ?? "";
            var value = InputDialog.Ask(this, a.Title, def.Label, initial);
            if (value == null) return;
            value = value.Trim();
            if (value.Length == 0 && !def.Optional) { MessageBox.Show(this, "Cette valeur est obligatoire.", "Office Toolkit"); return; }
            if (!string.IsNullOrEmpty(def.Key)) Settings.Set(def.Key, value);
            inputs.Add(value);
        }
        if (a.Inputs.Length > 0) Settings.Save();
        if (a.Confirm != null)
        {
            var text = a.Confirm.Replace("{user}", Profile?.Name ?? "l'utilisateur").Replace("{computer}", ComputerLabel);
            if (MessageBox.Show(this, text, a.Title, MessageBoxButton.YesNo, MessageBoxImage.Warning, MessageBoxResult.No) != MessageBoxResult.Yes) return;
        }
        await RunEngineAsync(a.Engine, a.Title, a.Has(ActionFlags.NeedsUser), a.Args, inputs, a.AllowDelete, forceLocal: cloud);
    }

    // ------------------------------------------------------------------ Élévation
    void Elevate_Click(object sender, RoutedEventArgs e) => Elevate();

    public void Elevate()
    {
        try
        {
            Process.Start(new ProcessStartInfo(Environment.ProcessPath!) { UseShellExecute = true, Verb = "runas" });
            Application.Current.Shutdown();
        }
        catch (System.ComponentModel.Win32Exception)
        {
            AddLog(LogLevel.Attention, "Élévation annulée.");
        }
    }
}
