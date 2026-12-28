using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Text;
using System.Windows;
using System.Windows.Controls;
using Microsoft.Win32;
using OfficeToolkit.Services;

namespace OfficeToolkit.Views;

public sealed class OdtPage : UserControl
{
    const string DownloadPage = "https://www.microsoft.com/download/details.aspx?id=49117";
    readonly MainWindow _main;
    readonly OdtOptions _o = new();
    readonly TextBox _xml = new()
    {
        IsReadOnly = true,
        FontFamily = new System.Windows.Media.FontFamily("Cascadia Mono, Consolas"),
        FontSize = 12.5,
        Background = new System.Windows.Media.SolidColorBrush(System.Windows.Media.Color.FromRgb(0x1F, 0x1F, 0x1F)),
        Foreground = new System.Windows.Media.SolidColorBrush(System.Windows.Media.Color.FromRgb(0xD4, 0xD4, 0xD4)),
        Padding = new Thickness(12),
        HorizontalScrollBarVisibility = ScrollBarVisibility.Auto,
        VerticalScrollBarVisibility = ScrollBarVisibility.Auto,
        MinHeight = 380,
    };
    readonly TextBox _setup = new() { IsReadOnly = true, Margin = new Thickness(0, 4, 0, 6) };
    readonly CheckBox _removeFirst = new() { Content = "Désinstallation complète des versions existantes avant d'installer (Office Toolkit)" };

    public OdtPage(MainWindow main)
    {
        _main = main;
        _setup.Text = _main.Settings.OdtSetupPath;
        System.Windows.Automation.AutomationProperties.SetName(_xml, "Fichier de configuration");
        System.Windows.Automation.AutomationProperties.SetName(_setup, "Chemin de setup.exe");

        var form = new StackPanel();
        form.Children.Add(Ui.H2("Produit"));
        foreach (var (id, label, detail) in OdtBuilder.Products)
        {
            var r = new RadioButton { GroupName = "prod", IsChecked = id == _o.ProductId, Content = Ui.Stack(0, new TextBlock { Text = label, FontWeight = FontWeights.SemiBold }, Ui.Small(detail)) };
            var pid = id;
            r.Checked += (_, _) => { _o.ProductId = pid; Update(); };
            form.Children.Add(r);
        }

        form.Children.Add(Spacer());
        form.Children.Add(Ui.H2("Canal de mises à jour"));
        var channel = new ComboBox { Width = 300, HorizontalAlignment = HorizontalAlignment.Left };
        foreach (var (id, label) in OdtBuilder.Channels) channel.Items.Add(new ComboBoxItem { Content = label, Tag = id });
        channel.SelectedIndex = 0;
        channel.SelectionChanged += (_, _) => { _o.Channel = (string)((ComboBoxItem)channel.SelectedItem).Tag; Update(); };
        System.Windows.Automation.AutomationProperties.SetName(channel, "Canal de mises à jour");
        form.Children.Add(channel);
        form.Children.Add(Ui.Small("Ignoré pour Office LTSC 2024 (canal PerpetualVL2024)."));

        form.Children.Add(Spacer());
        form.Children.Add(Ui.H2("Architecture et langues"));
        var x64 = new CheckBox { Content = "64 bits (migre une installation 32 bits)", IsChecked = true };
        x64.Click += (_, _) => { _o.Is64 = x64.IsChecked == true; Update(); };
        form.Children.Add(x64);
        var langs = new WrapPanel();
        foreach (var (id, label) in OdtBuilder.Languages)
        {
            var c = new CheckBox { Content = label, IsChecked = _o.Languages.Contains(id), Margin = new Thickness(0, 3, 14, 3) };
            var lid = id;
            c.Click += (_, _) => { if (c.IsChecked == true) _o.Languages.Add(lid); else _o.Languages.Remove(lid); Update(); };
            langs.Children.Add(c);
        }
        form.Children.Add(langs);

        form.Children.Add(Spacer());
        form.Children.Add(Ui.H2("Applications à ne pas installer"));
        var apps = new WrapPanel();
        foreach (var (id, label) in OdtBuilder.Apps)
        {
            var c = new CheckBox { Content = label, IsChecked = _o.ExcludeApps.Contains(id), Margin = new Thickness(0, 3, 14, 3) };
            var aid = id;
            c.Click += (_, _) => { if (c.IsChecked == true) _o.ExcludeApps.Add(aid); else _o.ExcludeApps.Remove(aid); Update(); };
            apps.Children.Add(c);
        }
        form.Children.Add(apps);

        form.Children.Add(Spacer());
        form.Children.Add(Ui.H2("Options"));
        form.Children.Add(Check("Retirer les anciennes versions MSI (2010, 2013, 2016)", _o.RemoveMsi, v => _o.RemoveMsi = v));
        form.Children.Add(Check("Installation silencieuse", _o.SilentDisplay, v => _o.SilentDisplay = v));
        form.Children.Add(Check("Mises à jour automatiques", _o.UpdatesEnabled, v => _o.UpdatesEnabled = v));
        form.Children.Add(Check("Activation sur ordinateur partagé (Bureau à distance, RDS)", _o.SharedComputerLicensing, v => _o.SharedComputerLicensing = v));
        form.Children.Add(_removeFirst);

        var right = new StackPanel();
        right.Children.Add(Ui.Row(Ui.H2("config.xml"),
            Ui.Button("Copier", () => { try { Clipboard.SetText(_xml.Text); } catch { } }),
            Ui.Button("Enregistrer…", Save)));
        right.Children.Add(_xml);
        var deploy = new StackPanel();
        deploy.Children.Add(Ui.H2("Installer"));
        deploy.Children.Add(Ui.Small("setup.exe de l'Office Deployment Tool (téléchargé sur le site de Microsoft, puis extrait) :"));
        deploy.Children.Add(_setup);
        deploy.Children.Add(Ui.Row(Ui.Button("Choisir setup.exe…", Pick), Ui.Button("Page de téléchargement Microsoft", () => Open(DownloadPage))));
        var install = Ui.Button("Installer sur le poste ciblé", async () => await InstallAsync(), "Primary");
        install.Margin = new Thickness(0, 10, 0, 0);
        install.HorizontalAlignment = HorizontalAlignment.Left;
        deploy.Children.Add(install);
        deploy.Children.Add(Ui.Small("Sur un poste distant, setup.exe et config.xml sont copiés dans C:\\OfficeToolkit\\Deploy puis lancés en administrateur. Office est téléchargé depuis Internet par le poste (15 à 60 minutes)."));
        right.Children.Add(Ui.Card(deploy, margin: new Thickness(0, 12, 0, 0)));

        var grid = new Grid();
        grid.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(1, GridUnitType.Star) });
        grid.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(18) });
        grid.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(1.1, GridUnitType.Star) });
        var formCard = Ui.Card(form);
        Grid.SetColumn(formCard, 0);
        Grid.SetColumn(right, 2);
        grid.Children.Add(formCard);
        grid.Children.Add(right);

        var root = new StackPanel();
        root.Children.Add(Ui.H1("Déploiement Office"));
        root.Children.Add(new TextBlock { Text = "Prépare le fichier de configuration de l'Office Deployment Tool et installe Office sur le poste ciblé.", Foreground = Ui.Soft, Margin = new Thickness(0, 6, 0, 14), TextWrapping = TextWrapping.Wrap });
        root.Children.Add(grid);
        Content = Ui.Scroll(root);
        Update();
    }

    static FrameworkElement Spacer() => new Border { Height = 12 };

    CheckBox Check(string label, bool value, Action<bool> set)
    {
        var c = new CheckBox { Content = label, IsChecked = value };
        c.Click += (_, _) => { set(c.IsChecked == true); Update(); };
        return c;
    }

    void Update() => _xml.Text = OdtBuilder.Build(_o);

    static void Open(string url)
    {
        try { Process.Start(new ProcessStartInfo(url) { UseShellExecute = true }); } catch { }
    }

    void Pick()
    {
        var d = new OpenFileDialog { Filter = "setup.exe|setup.exe|Programmes (*.exe)|*.exe", Title = "setup.exe de l'Office Deployment Tool" };
        if (d.ShowDialog() == true)
        {
            _setup.Text = d.FileName;
            _main.Settings.OdtSetupPath = d.FileName;
            _main.Settings.Save();
        }
    }

    void Save()
    {
        var d = new SaveFileDialog { FileName = "config.xml", Filter = "Configuration ODT (*.xml)|*.xml" };
        if (d.ShowDialog() == true) File.WriteAllText(d.FileName, _xml.Text, new UTF8Encoding(false));
    }

    async System.Threading.Tasks.Task InstallAsync()
    {
        if (!File.Exists(_setup.Text)) { MessageBox.Show(Window.GetWindow(this), "Choisissez d'abord setup.exe (bouton « Choisir setup.exe… »).", "Office Toolkit"); return; }
        if (_main.Computer == null && !MainWindow.IsAdmin)
        {
            if (MessageBox.Show(Window.GetWindow(this), "L'installation demande des droits administrateur. Relancer Office Toolkit en administrateur ?", "Office Toolkit", MessageBoxButton.YesNo) == MessageBoxResult.Yes) _main.Elevate();
            return;
        }
        var msg = $"Installer Office sur {_main.ComputerLabel} avec cette configuration ?\n\nLes applications Office ouvertes seront fermées.";
        if (_removeFirst.IsChecked == true) msg += "\n\nAvant : DÉSINSTALLATION COMPLÈTE des versions d'Office existantes.";
        if (MessageBox.Show(Window.GetWindow(this), msg, "Déploiement Office", MessageBoxButton.YesNo, MessageBoxImage.Warning, MessageBoxResult.No) != MessageBoxResult.Yes) return;

        var cfg = Path.Combine(Path.GetTempPath(), $"OfficeToolkit_config_{DateTime.Now:yyyyMMdd_HHmmss}.xml");
        File.WriteAllText(cfg, _xml.Text, new UTF8Encoding(false));
        if (_removeFirst.IsChecked == true)
        {
            var r = await _main.RunEngineAsync("Remove-OfficeComplete", "Désinstallation complète avant déploiement", needsUser: false);
            if (r == null || r.Cancelled) return;
        }
        await _main.RunEngineAsync("Install-OfficeOdt", "Installation Office (ODT)", needsUser: false,
            args: new Dictionary<string, object> { ["SetupPath"] = _setup.Text, ["ConfigPath"] = cfg });
    }
}
