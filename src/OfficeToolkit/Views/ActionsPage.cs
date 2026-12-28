using System.Windows;
using System.Windows.Controls;
using OfficeToolkit.Services;

namespace OfficeToolkit.Views;

/// <summary>Page d'une section : une carte par action du catalogue.</summary>
public sealed class ActionsPage : UserControl
{
    public ActionsPage(MainWindow main, string section)
    {
        var root = new StackPanel();
        root.Children.Add(Ui.H1(section));
        if (ActionCatalog.Intros.TryGetValue(section, out var intro))
            root.Children.Add(new TextBlock { Text = intro, Foreground = Ui.Soft, TextWrapping = TextWrapping.Wrap, Margin = new Thickness(0, 6, 0, 14), MaxWidth = 900, HorizontalAlignment = HorizontalAlignment.Left });

        var wrap = new WrapPanel();
        foreach (var a in ActionCatalog.In(section))
        {
            var tags = new WrapPanel { Margin = new Thickness(0, 8, 0, 0) };
            if (a.Has(ActionFlags.Admin)) tags.Children.Add(Ui.Badge("administrateur", "warn"));
            if (a.Has(ActionFlags.Session)) tags.Children.Add(Ui.Badge("session de l'utilisateur", "neutral"));
            if (a.Has(ActionFlags.Cloud)) tags.Children.Add(Ui.Badge("Microsoft 365", "neutral"));
            if (a.Engine == null && a.LocalFile != "wizard-outlook") tags.Children.Add(Ui.Badge("ce poste", "neutral"));
            else if (!a.Has(ActionFlags.Session) && !a.Has(ActionFlags.Cloud)) tags.Children.Add(Ui.Badge("à distance possible", "ok"));
            if (a.Confirm != null) tags.Children.Add(Ui.Badge("modifie le poste", "neutral"));

            var run = new Button
            {
                Content = a.LocalFile == "wizard-outlook" ? "Démarrer l'assistant" : a.Engine == null ? "Ouvrir" : "Lancer",
                Style = (Style)Application.Current.FindResource(a.Id == "rm-real" ? "Danger" : "Primary"),
                HorizontalAlignment = HorizontalAlignment.Left,
                Margin = new Thickness(0, 12, 0, 0),
                MinWidth = 96,
            };
            System.Windows.Automation.AutomationProperties.SetName(run, $"{run.Content} : {a.Title}");
            var action = a;
            run.Click += async (_, _) => await main.RunActionAsync(action);

            var body = new StackPanel();
            body.Children.Add(new TextBlock { Text = a.Title, FontWeight = FontWeights.SemiBold, FontSize = 15, TextWrapping = TextWrapping.Wrap });
            body.Children.Add(new TextBlock { Text = a.Description, Foreground = Ui.Soft, FontSize = 13, TextWrapping = TextWrapping.Wrap, Margin = new Thickness(0, 4, 0, 0) });
            body.Children.Add(tags);
            body.Children.Add(run);
            var card = Ui.Card(body, margin: new Thickness(0, 0, 12, 12));
            card.Width = 320;
            wrap.Children.Add(card);
        }
        root.Children.Add(wrap);
        Content = Ui.Scroll(root);
    }
}
