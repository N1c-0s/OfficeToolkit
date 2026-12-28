using System;
using System.Collections.Generic;
using System.Linq;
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

        var root = new DockPanel();
        var top = Ui.Stack(8,
            Ui.H1("Postes distants"),
            Ui.Small("Les actions passent par PowerShell à distance (WinRM) avec votre compte administrateur du domaine. Rien n'apparaît chez l'utilisateur. Les actions « session de l'utilisateur » restent à lancer sur son poste."),
            Ui.Row(new TextBlock { Text = "Filtrer", VerticalAlignment = VerticalAlignment.Center, Margin = new Thickness(0, 0, 8, 0) }, _filter, load, target, diag, local),
            _count);
        top.Margin = new Thickness(0, 0, 0, 12);
        DockPanel.SetDock(top, Dock.Top);
        root.Children.Add(top);
        var help = Ui.Card(Ui.Stack(4,
            Ui.H2("Prérequis sur les postes"),
            Ui.Small("WinRM activé par GPO : Configuration ordinateur > Stratégies > Modèles d'administration > Composants Windows > Gestion à distance de Windows > Service WinRM > « Autoriser la gestion à distance du serveur via WinRM », règle de pare-feu « Gestion à distance de Windows » ouverte, service WinRM en démarrage automatique. Ou, sur un poste : winrm quickconfig.")),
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
}
