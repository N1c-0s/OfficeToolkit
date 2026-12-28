using System;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Text;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;
using Microsoft.Win32;
using OfficeToolkit.Services;

namespace OfficeToolkit.Views;

public sealed class ReportPage : UserControl
{
    readonly MainWindow _main;
    readonly TextBox _ticket = new() { Margin = new Thickness(0, 4, 0, 10) };
    readonly TextBox _subject = new() { Margin = new Thickness(0, 4, 0, 10), Text = "Outlook ne démarre plus" };
    readonly TextBox _note = new() { Margin = new Thickness(0, 4, 0, 10), AcceptsReturn = true, TextWrapping = TextWrapping.Wrap, MinHeight = 80 };
    readonly TextBox _tech = new() { Margin = new Thickness(0, 4, 0, 10) };
    readonly CheckBox _resolved = new() { Content = "Résolu", IsChecked = true };
    readonly CheckBox _findings = new() { Content = "Inclure les constats du diagnostic", IsChecked = true };
    readonly CheckBox _log = new() { Content = "Inclure le journal complet" };
    readonly ListView _runs = new() { MinHeight = 260, BorderBrush = Ui.Line };

    public ReportPage(MainWindow main)
    {
        _main = main;
        _tech.Text = main.Settings.Technician;
        _ticket.Text = $"T-{DateTime.Now:yyyy-MMdd}";
        foreach (var (box, name) in new[] { (_ticket, "Numéro de ticket"), (_subject, "Problème"), (_note, "Note du technicien"), (_tech, "Technicien") })
            System.Windows.Automation.AutomationProperties.SetName(box, name);

        var form = new StackPanel();
        form.Children.Add(Ui.Small("Numéro de ticket")); form.Children.Add(_ticket);
        form.Children.Add(Ui.Small("Problème")); form.Children.Add(_subject);
        form.Children.Add(Ui.Small("Note du technicien (cause, solution)")); form.Children.Add(_note);
        form.Children.Add(Ui.Small("Technicien")); form.Children.Add(_tech);
        form.Children.Add(_resolved); form.Children.Add(_findings); form.Children.Add(_log);
        var save = Ui.Button("Enregistrer le rapport HTML…", Save, "Primary");
        save.Margin = new Thickness(0, 12, 0, 6);
        form.Children.Add(save);
        form.Children.Add(Ui.Button("Ouvrir dans le navigateur", OpenInBrowser));
        var copy = Ui.Button("Copier le résumé pour le ticket", Copy);
        copy.Margin = new Thickness(0, 6, 0, 0);
        form.Children.Add(copy);

        var gv = new GridView();
        gv.Columns.Add(new GridViewColumn { Header = "Heure", DisplayMemberBinding = new Binding(nameof(ActionRun.TimeText)), Width = 60 });
        gv.Columns.Add(new GridViewColumn { Header = "Action", DisplayMemberBinding = new Binding(nameof(ActionRun.Title)), Width = 260 });
        gv.Columns.Add(new GridViewColumn { Header = "Cible", DisplayMemberBinding = new Binding(nameof(ActionRun.Target)), Width = 200 });
        gv.Columns.Add(new GridViewColumn { Header = "Résultat", DisplayMemberBinding = new Binding(nameof(ActionRun.Status)), Width = 90 });
        gv.Columns.Add(new GridViewColumn { Header = "Détail", DisplayMemberBinding = new Binding(nameof(ActionRun.Details)), Width = 300 });
        _runs.View = gv;
        var right = Ui.Stack(6, Ui.H2("Actions de cette session"), Ui.Small("Toutes les actions lancées depuis l'ouverture de l'outil figurent dans le rapport."), _runs);
        IsVisibleChanged += (_, _) => { if (IsVisible) _runs.ItemsSource = _main.Runs.ToList(); };

        var grid = new Grid();
        grid.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(320) });
        grid.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(18) });
        grid.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(1, GridUnitType.Star) });
        var formCard = Ui.Card(form);
        var rightCard = Ui.Card(right);
        Grid.SetColumn(rightCard, 2);
        grid.Children.Add(formCard);
        grid.Children.Add(rightCard);

        var root = new StackPanel();
        root.Children.Add(Ui.H1("Rapport de ticket"));
        root.Children.Add(new TextBlock { Text = "Un fichier HTML autonome à joindre au ticket ou à envoyer par e-mail.", Foreground = Ui.Soft, Margin = new Thickness(0, 6, 0, 14) });
        root.Children.Add(grid);
        Content = Ui.Scroll(root);
    }

    ReportData Data()
    {
        _main.Settings.Technician = _tech.Text.Trim();
        _main.Settings.Save();
        return new ReportData
        {
            Ticket = _ticket.Text.Trim(),
            Subject = _subject.Text.Trim(),
            Note = _note.Text.Trim(),
            Technician = _tech.Text.Trim(),
            Computer = _main.ComputerLabel,
            User = _main.Profile?.Name ?? "",
            Resolved = _resolved.IsChecked == true,
            Findings = _findings.IsChecked == true ? _main.LastFindings.ToList() : new(),
            Runs = _main.Runs.ToList(),
            Log = _main.Log.ToList(),
            IncludeLog = _log.IsChecked == true,
        };
    }

    string SafeName() => string.Concat(($"Rapport_{_ticket.Text}_{_main.ComputerLabel}").Select(c => Path.GetInvalidFileNameChars().Contains(c) ? '_' : c));

    void Save()
    {
        var d = new SaveFileDialog { FileName = SafeName() + ".html", Filter = "Page web (*.html)|*.html" };
        if (d.ShowDialog() != true) return;
        File.WriteAllText(d.FileName, ReportBuilder.Html(Data()), new UTF8Encoding(true));
        _main.AddLog(LogLevel.Ok, $"Rapport enregistré : {d.FileName}");
    }

    void OpenInBrowser()
    {
        var f = Path.Combine(Path.GetTempPath(), SafeName() + ".html");
        File.WriteAllText(f, ReportBuilder.Html(Data()), new UTF8Encoding(true));
        try { Process.Start(new ProcessStartInfo(f) { UseShellExecute = true }); } catch (Exception ex) { _main.AddLog(LogLevel.Erreur, ex.Message); }
    }

    void Copy()
    {
        try { Clipboard.SetText(ReportBuilder.Text(Data())); _main.AddLog(LogLevel.Ok, "Résumé copié dans le presse-papiers."); } catch { }
    }
}
