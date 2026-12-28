using System;
using System.Collections.Generic;
using System.Linq;
using System.Security.Principal;
using System.Text.Json;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using OfficeToolkit.Services;

namespace OfficeToolkit.Views;

/// <summary>
/// Assistant « Outlook ne démarre pas » : enchaîne les étapes du guide et s'arrête dès qu'Outlook redémarre.
/// Tourne dans la session de l'utilisateur, sur son poste.
/// </summary>
public sealed class OutlookWizard : Window
{
    readonly MainWindow _main;
    readonly List<(TextBlock Mark, TextBlock Text, TextBlock Detail)> _rows = new();
    readonly TextBlock _result = new() { TextWrapping = TextWrapping.Wrap, FontSize = 14, Margin = new Thickness(0, 14, 0, 0) };
    readonly Button _start;
    readonly List<string> _done = new();

    static readonly string[] Steps =
    {
        "Démarrage normal d'Outlook",
        "Mode sans échec (compléments)",
        "Réinitialisation du volet de navigation",
        "Boîtes ajoutées automatiquement (Exchange Online)",
        "Réinitialisation de la configuration Outlook",
        "Nettoyage des identifiants Microsoft 365",
    };

    public OutlookWizard(MainWindow main)
    {
        _main = main;
        Owner = main;
        Title = "Assistant : Outlook ne démarre pas";
        Width = 660;
        SizeToContent = SizeToContent.Height;
        ResizeMode = ResizeMode.NoResize;
        WindowStartupLocation = WindowStartupLocation.CenterOwner;
        Background = Brushes.White;

        var root = new StackPanel { Margin = new Thickness(22) };
        root.Children.Add(Ui.H1("Outlook ne démarre pas"));
        root.Children.Add(new TextBlock
        {
            Text = $"Utilisateur : {main.Profile?.Name}. L'assistant teste Outlook après chaque étape et s'arrête dès qu'il s'ouvre normalement deux fois de suite. Les étapes qui modifient le poste demandent une confirmation et sont sauvegardées.",
            TextWrapping = TextWrapping.Wrap, Foreground = Ui.Soft, Margin = new Thickness(0, 6, 0, 14),
        });
        var list = new StackPanel();
        for (var i = 0; i < Steps.Length; i++)
        {
            var mark = new TextBlock { Text = "○", Width = 26, FontSize = 16, Foreground = Ui.Soft };
            var text = new TextBlock { Text = $"{i + 1}. {Steps[i]}", FontSize = 14, TextWrapping = TextWrapping.Wrap };
            var detail = new TextBlock { FontSize = 12.5, Foreground = Ui.Soft, TextWrapping = TextWrapping.Wrap };
            var row = new DockPanel { Margin = new Thickness(0, 4, 0, 4) };
            DockPanel.SetDock(mark, Dock.Left);
            row.Children.Add(mark);
            row.Children.Add(Ui.Stack(1, text, detail));
            list.Children.Add(row);
            _rows.Add((mark, text, detail));
        }
        root.Children.Add(Ui.Card(list));
        root.Children.Add(_result);
        _start = Ui.Button("Démarrer l'assistant", async () => await RunAsync(), "Primary");
        var close = Ui.Button("Fermer", Close);
        var buttons = Ui.Row(_start, close);
        buttons.HorizontalAlignment = HorizontalAlignment.Right;
        buttons.Margin = new Thickness(0, 16, 0, 0);
        root.Children.Add(buttons);
        Content = root;
        Closing += (_, e) => { if (_main.IsBusy) { e.Cancel = true; MessageBox.Show(this, "Attendez la fin de l'étape en cours, ou arrêtez-la depuis le journal.", Title); } };
    }

    void Mark(int i, string state, string detail = "")
    {
        var (mark, text, det) = _rows[i];
        (mark.Text, mark.Foreground) = state switch
        {
            "run" => ("▶", (Brush)Brushes.RoyalBlue),
            "ok" => ("✓", Brushes.ForestGreen),
            "fail" => ("✗", Brushes.Firebrick),
            "skip" => ("–", Ui.Soft),
            _ => ("○", Ui.Soft),
        };
        text.FontWeight = state == "run" ? FontWeights.SemiBold : FontWeights.Normal;
        det.Text = detail;
    }

    bool Ask(string text, MessageBoxResult def = MessageBoxResult.Yes) =>
        MessageBox.Show(this, text, Title, MessageBoxButton.YesNo, MessageBoxImage.Question, def) == MessageBoxResult.Yes;

    async Task<bool?> TestAsync(string title, string sw = "", bool twice = false, bool leaveOpen = true)
    {
        var r = await _main.RunEngineAsync("Test-OutlookStart", title, needsUser: false,
            args: new Dictionary<string, object> { ["Switch"] = sw, ["Twice"] = twice, ["LeaveOpen"] = leaveOpen });
        if (r == null || r.Cancelled) return null;
        var j = r.Json.FirstOrDefault(x => MainWindow.Str(x, "Kind") == "olstart");
        var detected = j.ValueKind == JsonValueKind.Object && j.TryGetProperty("Ok", out var ok) && ok.ValueKind == JsonValueKind.True;
        if (!detected) return false;
        return Ask(twice
            ? "Outlook s'est ouvert, a été fermé puis s'est rouvert.\n\nConfirmez-vous qu'il fonctionne normalement (boîte de réception affichée) ?"
            : "Outlook semble s'être ouvert.\n\nConfirmez-vous qu'il fonctionne normalement (boîte de réception affichée) ?");
    }

    void Finish(bool resolved, string message)
    {
        _result.Text = message;
        _result.Foreground = resolved ? Brushes.ForestGreen : Brushes.Firebrick;
        _main.Runs.Add(new ActionRun
        {
            Time = DateTime.Now,
            Title = "Assistant « Outlook ne démarre pas »",
            Target = _main.TargetText(),
            Status = resolved ? "Résolu" : "Non résolu",
            Details = string.Join(" → ", _done),
        });
        _main.AddLog(resolved ? LogLevel.Ok : LogLevel.Attention, "Assistant Outlook : " + message);
        _start.Content = "Relancer l'assistant";
        _start.IsEnabled = true;
    }

    async Task RunAsync()
    {
        if (_main.Computer != null)
        {
            MessageBox.Show(this, "L'assistant lance Outlook : il doit tourner sur le poste de l'utilisateur, dans sa session.\n\nOuvrez Office Toolkit sur ce poste, dans la session de l'utilisateur.", Title);
            return;
        }
        if (_main.Profile == null || _main.Profile.Sid != WindowsIdentity.GetCurrent().User?.Value)
        {
            MessageBox.Show(this, $"L'assistant lance Outlook pour le compte qui exécute l'outil ({Environment.UserName}).\n\nChoisissez cet utilisateur en haut de la fenêtre, ou lancez Office Toolkit sans élévation dans la session de l'utilisateur concerné.", Title);
            return;
        }
        _start.IsEnabled = false;
        _done.Clear();
        _result.Text = "";
        for (var i = 0; i < Steps.Length; i++) Mark(i, "");

        // 1. Démarrage normal
        Mark(0, "run", "Fermeture d'Outlook puis lancement.");
        var t = await TestAsync("Assistant 1 : démarrage normal");
        if (t == null) { Finish(false, "Assistant arrêté."); return; }
        if (t == true) { Mark(0, "ok", "Outlook démarre."); _done.Add("Démarrage normal OK"); Finish(true, "Outlook démarre normalement : aucune correction nécessaire."); return; }
        Mark(0, "fail", "Outlook ne s'ouvre pas."); _done.Add("Démarrage normal en échec");

        // 2. Mode sans échec
        Mark(1, "run", "outlook.exe /safe");
        t = await TestAsync("Assistant 2 : mode sans échec", "/safe", leaveOpen: false);
        if (t == null) { Finish(false, "Assistant arrêté."); return; }
        if (t == true)
        {
            Mark(1, "ok", "Outlook s'ouvre en mode sans échec : un complément est en cause.");
            _done.Add("Mode sans échec OK : complément en cause");
            await _main.RunEngineAsync("Show-OutlookAddins", "Liste des compléments Outlook", needsUser: true);
            Finish(true, "Cause trouvée : un complément bloque Outlook. Dans Outlook : Fichier > Options > Compléments > Gérer : Compléments COM > Atteindre. Décochez-les tous, puis réactivez-les un par un. La liste est dans le journal.");
            return;
        }
        Mark(1, "fail", "Échec aussi en mode sans échec : les compléments ne sont pas en cause."); _done.Add("Mode sans échec en échec");

        // 3. Volet de navigation
        Mark(2, "run", "outlook.exe /resetnavpane, puis deux lancements.");
        t = await TestAsync("Assistant 3 : volet de navigation", "/resetnavpane", leaveOpen: false);
        if (t == null) { Finish(false, "Assistant arrêté."); return; }
        if (t == true)
        {
            t = await TestAsync("Assistant 3 : vérification (deux lancements)", twice: true);
            if (t == true) { Mark(2, "ok", "Outlook redémarre."); _done.Add("Volet réinitialisé : résolu"); Finish(true, "Résolu par la réinitialisation du volet de navigation."); return; }
        }
        Mark(2, "fail", "Sans effet."); _done.Add("Volet réinitialisé : sans effet");

        // 4. Boîtes ajoutées automatiquement
        Mark(3, "run", "Recherche des boîtes sur lesquelles l'utilisateur a un accès total.");
        var email = InputDialog.Ask(this, Title, "Adresse e-mail de l'utilisateur, pour vérifier les boîtes ajoutées automatiquement.\n\nAnnuler pour passer cette étape.", "");
        if (string.IsNullOrWhiteSpace(email))
        {
            Mark(3, "skip", "Étape passée."); _done.Add("Boîtes : non vérifiées");
        }
        else
        {
            var upn = InputDialog.Ask(this, Title, "Compte administrateur Microsoft 365 (adresse e-mail)", _main.Settings.AdminUpn);
            if (string.IsNullOrWhiteSpace(upn)) { Mark(3, "skip", "Étape passée."); _done.Add("Boîtes : non vérifiées"); }
            else
            {
                _main.Settings.AdminUpn = upn.Trim(); _main.Settings.Save();
                var r = await _main.RunEngineAsync("Find-AutoMappedMailboxes", "Assistant 4 : boîtes ajoutées automatiquement", needsUser: false,
                    inputs: new List<string> { upn.Trim(), email.Trim() }, forceLocal: true);
                var j = r?.Json.FirstOrDefault(x => MainWindow.Str(x, "Kind") == "automap");
                var boxes = new List<string>();
                if (j is JsonElement je && je.ValueKind == JsonValueKind.Object && je.TryGetProperty("Mailboxes", out var mb) && mb.ValueKind == JsonValueKind.Array)
                    boxes = mb.EnumerateArray().Select(x => x.ToString()).ToList();
                if (boxes.Count == 0)
                {
                    Mark(3, "ok", "Aucune autre boîte avec accès total."); _done.Add("Boîtes : aucune");
                }
                else if (Ask($"L'utilisateur a un accès total sur : {string.Join(", ", boxes)}.\n\nArrêter leur ajout automatique dans Outlook ? L'accès est conservé : il pourra les ajouter lui-même ou les ouvrir sur outlook.office.com."))
                {
                    await _main.RunEngineAsync("Disable-MailboxAutoMapping", "Assistant 4 : arrêt de l'ajout automatique", needsUser: false,
                        inputs: new List<string> { upn.Trim(), email.Trim(), string.Join(";", boxes) }, forceLocal: true);
                    Mark(3, "ok", $"Ajout automatique arrêté pour {boxes.Count} boîte(s). Effet côté serveur : 30 min à quelques heures.");
                    _done.Add($"Boîtes : ajout automatique arrêté ({string.Join(", ", boxes)})");
                }
                else { Mark(3, "skip", $"{boxes.Count} boîte(s) laissée(s) telles quelles."); _done.Add("Boîtes : laissées"); }
            }
        }

        // 5. Réinitialisation de la configuration Outlook
        Mark(4, "run", "Clé 16.0\\Outlook et dossiers AppData renommés (sauvegardés).");
        if (!Ask($"Réinitialiser la configuration Outlook de {_main.Profile.Name} ?\n\nClé HKU\\<SID>\\Software\\Microsoft\\Office\\16.0\\Outlook exportée puis renommée, dossiers AppData Outlook renommés. Le courrier, les signatures et les .pst sont conservés. Le profil sera à recréer.\n\nC'est la correction qui règle le plus souvent ce problème.", MessageBoxResult.No))
        {
            Mark(4, "skip", "Refusé."); _done.Add("Réinitialisation refusée");
            Finish(false, "Arrêté avant la réinitialisation de la configuration Outlook.");
            return;
        }
        var rr = await _main.RunEngineAsync("Reset-OutlookConfig", "Assistant 5 : réinitialisation de la configuration Outlook", needsUser: true);
        if (rr == null || rr.Cancelled || rr.Worst == LogLevel.Erreur) { Mark(4, "fail", "La réinitialisation a échoué : voir le journal."); _done.Add("Réinitialisation en échec"); Finish(false, "La réinitialisation a échoué : voir le journal (fichier verrouillé ? redémarrer le PC puis relancer)."); return; }
        await _main.RunEngineAsync("Start-OutlookPlain", "Assistant 5 : création du profil", needsUser: false);
        MessageBox.Show(this, "Outlook s'ouvre et propose de créer le profil.\n\n1. Configurez le compte de l'utilisateur.\n2. Attendez que la boîte de réception s'affiche.\n3. Fermez Outlook.\n4. Cliquez sur OK pour vérifier.", Title, MessageBoxButton.OK, MessageBoxImage.Information);
        t = await TestAsync("Assistant 5 : vérification (deux lancements)", twice: true);
        if (t == true) { Mark(4, "ok", "Outlook redémarre."); _done.Add("Configuration réinitialisée : résolu"); Finish(true, "Résolu par la réinitialisation de la configuration Outlook de la session. La sauvegarde est restaurable depuis Sauvegardes."); return; }
        Mark(4, "fail", "Outlook ne redémarre toujours pas."); _done.Add("Configuration réinitialisée : sans effet");

        // 6. Identifiants Microsoft 365
        Mark(5, "run", "OneAuth, IdentityCache, Common\\Identity, Gestionnaire d'identification.");
        if (!Ask("Nettoyer les identifiants Microsoft 365 de l'utilisateur ?\n\nOffice et Teams seront fermés ; il faudra se reconnecter.", MessageBoxResult.No))
        {
            Mark(5, "skip", "Refusé."); _done.Add("Identifiants : refusé");
        }
        else
        {
            await _main.RunEngineAsync("Clear-M365Identity", "Assistant 6 : nettoyage des identifiants", needsUser: true);
            MessageBox.Show(this, "Outlook va être relancé : reconnectez le compte si Outlook le demande, puis fermez-le et cliquez sur OK.", Title);
            await _main.RunEngineAsync("Start-OutlookPlain", "Assistant 6 : reconnexion", needsUser: false);
            MessageBox.Show(this, "Quand Outlook est reconnecté, fermez-le et cliquez sur OK pour vérifier.", Title);
            t = await TestAsync("Assistant 6 : vérification (deux lancements)", twice: true);
            if (t == true) { Mark(5, "ok", "Outlook redémarre."); _done.Add("Identifiants nettoyés : résolu"); Finish(true, "Résolu par le nettoyage des identifiants Microsoft 365."); return; }
            Mark(5, "fail", "Sans effet."); _done.Add("Identifiants nettoyés : sans effet");
        }

        Finish(false, "Non résolu. Suite conseillée : testez un autre compte dans une autre session Windows sur ce poste. S'il plante aussi : réparation en ligne d'Office (Installation et réparation). S'il fonctionne : le compte de l'utilisateur est en cause, testez-le sur un autre poste et vérifiez ses droits Exchange.");
    }
}
