using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text.Json;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using OfficeToolkit.Services;

namespace OfficeToolkit.Views;

public sealed class DiagnosticPage : UserControl
{
    readonly MainWindow _main;
    readonly TextBlock _title = Ui.H1("Diagnostic");
    readonly TextBlock _subtitle = Ui.Small("Choisissez le poste et l'utilisateur, puis lancez l'analyse.");
    readonly UniformGrid _cards = new() { Columns = 4, Margin = new Thickness(0, 14, 0, 14) };
    readonly StackPanel _alerts = new();

    sealed record Alert(string Kind, string Title, string Detail, string? ActionId, string? Page, string ButtonText);

    public DiagnosticPage(MainWindow main)
    {
        _main = main;
        var analyze = Ui.Button("Analyser", async () => await _main.RefreshSummaryAsync(), "Primary");
        var full = Ui.Button("Analyse détaillée dans le journal", async () => await _main.RunActionAsync(ActionCatalog.Get("diag-full")));
        var head = new DockPanel { LastChildFill = true };
        var wizard = Ui.Button("Outlook ne démarre pas", async () => await _main.RunActionAsync(ActionCatalog.Get("ol-wizard")));
        var buttons = Ui.Row(analyze, full, wizard);
        DockPanel.SetDock(buttons, Dock.Right);
        head.Children.Add(buttons);
        head.Children.Add(Ui.Stack(4, _title, _subtitle));

        var root = new StackPanel();
        root.Children.Add(head);
        root.Children.Add(_cards);
        root.Children.Add(_alerts);
        Content = Ui.Scroll(root);
        _main.SummaryChanged += Render;
        Render();
    }

    static Border InfoCard(string label, string value, string detail, string badge, string kind)
    {
        var s = new StackPanel();
        s.Children.Add(Ui.Small(label));
        s.Children.Add(new TextBlock { Text = value, FontSize = 16.5, FontWeight = FontWeights.SemiBold, TextWrapping = TextWrapping.Wrap, Margin = new Thickness(0, 4, 0, 2) });
        s.Children.Add(Ui.Small(detail));
        var b = Ui.Badge(badge, kind);
        b.Margin = new Thickness(0, 8, 0, 0);
        s.Children.Add(b);
        return Ui.Card(s, margin: new Thickness(0, 0, 12, 0));
    }

    void Render()
    {
        _cards.Children.Clear();
        _alerts.Children.Clear();
        if (_main.LastSummary is not JsonElement s)
        {
            _title.Text = $"Diagnostic de {_main.ComputerLabel}";
            _subtitle.Text = "Choisissez l'utilisateur, puis cliquez sur Analyser.";
            return;
        }
        string S(string n) => MainWindow.Str(s, n);
        var alerts = new List<Alert>();

        // Office
        var product = S("OfficeProduct");
        var version = S("OfficeVersion");
        var officeKind = "ok"; var officeBadge = "OK";
        if (string.IsNullOrEmpty(product))
        {
            officeKind = "error"; officeBadge = "Non détecté";
            alerts.Add(new("error", "Aucune installation Office Click-to-Run détectée", "Installer Office, ou vérifier une ancienne installation MSI.", "inst-list", null, "Lister les installations"));
        }
        else if (product.Contains("2016") || product.Contains("2019"))
        {
            officeKind = "warn"; officeBadge = "Fin de support";
            alerts.Add(new("warn", "Office 2016/2019 n'est plus pris en charge depuis octobre 2025", "Prévoir Microsoft 365 Apps : préparer une configuration de déploiement.", null, "Déploiement Office", "Préparer le déploiement"));
        }
        if (s.TryGetProperty("OfficeMajorVersions", out var majors) && majors.ValueKind == JsonValueKind.Array && majors.GetArrayLength() > 1)
            alerts.Add(new("warn", "Plusieurs versions d'Office installées", "Deux Outlook sur un poste provoquent des conflits de profil.", "inst-list", null, "Voir les versions"));
        _cards.Children.Add(InfoCard("Office", string.IsNullOrEmpty(product) ? "Non détecté" : product.Split(',')[0], $"{version} · {S("OfficePlatform")} · {S("OfficeCulture")}", officeBadge, officeKind));

        // Outlook
        var profiles = new List<string>();
        var def = "";
        if (s.TryGetProperty("Outlook", out var ol) && ol.ValueKind == JsonValueKind.Object)
        {
            if (ol.TryGetProperty("Profiles", out var pr) && pr.ValueKind == JsonValueKind.Array) profiles = pr.EnumerateArray().Select(x => x.ToString()).ToList();
            def = MainWindow.Str(ol, "Default");
            if (ol.TryGetProperty("Office15Key", out var k15) && k15.ValueKind == JsonValueKind.True)
                alerts.Add(new("info", "Restes d'Office 2013 dans le profil utilisateur", "Sans conséquence le plus souvent ; à vérifier si Outlook est instable.", "inst-list", null, "Lister les installations"));
        }
        double ostGb = 0;
        if (s.TryGetProperty("DataFiles", out var files) && files.ValueKind == JsonValueKind.Array)
            foreach (var f in files.EnumerateArray())
            {
                var path = MainWindow.Str(f, "Path");
                var gb = f.TryGetProperty("SizeGb", out var g) && g.ValueKind == JsonValueKind.Number ? g.GetDouble() : 0;
                ostGb += gb;
                if (path.EndsWith(".pst", StringComparison.OrdinalIgnoreCase) && gb > 40)
                    alerts.Add(new("warn", $"Fichier .pst de {gb:0.#} Go", path, "ol-files", null, "Voir les fichiers"));
                if (path.Contains("OneDrive", StringComparison.OrdinalIgnoreCase))
                    alerts.Add(new("warn", "Fichier de données Outlook dans un dossier OneDrive", path, "ol-files", null, "Voir les fichiers"));
            }
        _cards.Children.Add(InfoCard("Outlook", profiles.Count == 0 ? "Aucun profil" : $"{profiles.Count} profil(s) · {ostGb.ToString("0.#", CultureInfo.GetCultureInfo("fr-FR"))} Go",
            string.IsNullOrEmpty(def) ? "Pas de profil par défaut" : $"Profil par défaut : {def}", profiles.Count == 0 ? "À créer" : "Profil présent", profiles.Count == 0 ? "warn" : "ok"));

        // WebDAV
        var wc = S("WebClientStatus");
        long limit = s.TryGetProperty("WebDavLimitBytes", out var lim) && lim.ValueKind == JsonValueKind.Number ? lim.GetInt64() : 0;
        var voltn = s.TryGetProperty("VoltnClient", out var vc) && vc.ValueKind == JsonValueKind.True;
        var davKind = "ok"; var davBadge = "OK";
        if (wc == "Absent") { davKind = "neutral"; davBadge = "WebDAV absent"; }
        else
        {
            if (wc != "Running")
            {
                davKind = "warn"; davBadge = "WebClient arrêté";
                alerts.Add(new("warn", "Service WebClient arrêté", "Les lecteurs WebDAV (Voltn) ne fonctionnent pas.", "dav-restart", null, "Redémarrer WebClient"));
            }
            if (limit > 0 && limit <= 50_000_000)
            {
                if (davKind == "ok") { davKind = "warn"; davBadge = "Limite basse"; }
                alerts.Add(new("warn", "Fichiers WebDAV limités à 50 Mo", "Les gros classeurs du lecteur Voltn échouent sans message clair.", "dav-limit", null, "Passer à 4 Go"));
            }
        }
        _cards.Children.Add(InfoCard("Fichiers WebDAV", voltn ? "Client Voltn installé" : "Sans client Voltn",
            wc == "Absent" ? "Service WebClient absent" : $"WebClient : {(wc == "Running" ? "en marche" : wc)} · limite {limit / 1_000_000} Mo", davBadge, davKind));

        // Poste
        var free = s.TryGetProperty("FreeGb", out var fg) && fg.ValueKind == JsonValueKind.Number ? fg.GetDouble() : -1;
        var diskKind = free >= 0 && free < 5 ? "error" : "ok";
        if (diskKind == "error") alerts.Add(new("error", $"Moins de 5 Go libres sur C: ({free:0.#} Go)", "Outlook, les mises à jour et les réparations peuvent échouer.", null, null, ""));
        _cards.Children.Add(InfoCard("Poste", S("Os").Replace("Microsoft ", ""), free >= 0 ? $"{free:0.#} Go libres sur C:" : "Espace disque inconnu", diskKind == "ok" ? "OK" : "Disque plein", diskKind));

        _main.LastFindings = alerts.Select(a => a.Title).ToList();
        var count = alerts.Count(a => a.Kind != "info");
        _title.Text = count == 0 ? $"Aucun point d'alerte sur {S("Computer")}" : $"{count} point(s) à corriger sur {S("Computer")}";
        _subtitle.Text = $"Analyse du {DateTime.Now:dd/MM/yyyy à HH:mm} · utilisateur {S("User")}";

        if (alerts.Count == 0) return;
        var list = new StackPanel();
        foreach (var a in alerts)
        {
            var row = new DockPanel { Margin = new Thickness(0, 0, 0, 10) };
            if (a.ActionId != null || a.Page != null)
            {
                var b = Ui.Button(a.ButtonText, async () =>
                {
                    if (a.Page != null) _main.ShowPage(a.Page);
                    else await _main.RunActionAsync(ActionCatalog.Get(a.ActionId!));
                }, a.ActionId != null ? "Primary" : null);
                b.VerticalAlignment = VerticalAlignment.Center;
                DockPanel.SetDock(b, Dock.Right);
                row.Children.Add(b);
            }
            var badge = Ui.Badge(a.Kind == "error" ? "Erreur" : a.Kind == "warn" ? "Attention" : "Info", a.Kind == "info" ? "neutral" : a.Kind);
            badge.VerticalAlignment = VerticalAlignment.Top;
            DockPanel.SetDock(badge, Dock.Left);
            row.Children.Add(badge);
            row.Children.Add(Ui.Stack(2, new TextBlock { Text = a.Title, FontWeight = FontWeights.SemiBold, TextWrapping = TextWrapping.Wrap }, Ui.Small(a.Detail)));
            list.Children.Add(row);
        }
        _alerts.Children.Add(Ui.Card(list));
    }
}
