using System.Collections.Generic;
using System.Linq;

namespace OfficeToolkit.Services;

public static class ActionCatalog
{
    public const string Diagnostic = "Diagnostic";
    public const string Outlook = "Outlook";
    public const string Connexion = "Connexion et licences";
    public const string Installation = "Installation et réparation";
    public const string Teams = "Teams et OneDrive";
    public const string WebDav = "Fichiers et WebDAV";
    public const string Comptes = "Comptes et sécurité";
    public const string Sauvegardes = "Sauvegardes et restauration";

    public static readonly Dictionary<string, string> Intros = new()
    {
        [Outlook] = "Ordre conseillé : mode sans échec, réinitialisation du volet, puis réinitialisation complète de la configuration (correction la plus efficace).",
        [Connexion] = "Mots de passe redemandés en boucle, « produit sans licence », compte qui ne se connecte plus.",
        [Installation] = "Toujours essayer la réparation rapide avant la réparation en ligne. La désinstallation complète retire TOUTES les versions d'Office.",
        [Teams] = "Vider le cache Teams règle la plupart des lenteurs, statuts figés et photos manquantes.",
        [WebDav] = "Fichiers Excel bloqués, en lecture seule ou macros refusées sur un lecteur WebDAV (Voltn / NetExplorer, NAS…).",
        [Comptes] = "Actions Exchange Online avec votre compte administrateur Microsoft 365 (module ExchangeOnlineManagement, installé si besoin).",
        [Sauvegardes] = "Chaque action qui modifie le poste exporte le registre et renomme les dossiers au lieu de les supprimer.",
    };

    static readonly InputDef Upn = new("Compte administrateur Microsoft 365 (adresse e-mail)", "AdminUpn");

    public static readonly List<ActionDef> All = new()
    {
        // Diagnostic
        new() { Id = "diag-full", Section = Diagnostic, Title = "Analyse détaillée", Description = "Versions, doublons, profils Outlook, fichiers de données, disque, applications ouvertes : tout dans le journal.", Engine = "Invoke-Diagnostic", Flags = ActionFlags.NeedsUser },
        new() { Id = "stop-office", Section = Diagnostic, Title = "Fermer les applications Office", Description = "Outlook, Word, Excel, PowerPoint, OneNote, Access, Publisher, Visio, Project.", Engine = "Stop-OfficeApps", Confirm = "Fermer toutes les applications Office sur {computer} ? Les documents non enregistrés seront perdus." },
        new() { Id = "stop-all", Section = Diagnostic, Title = "Fermer Office, Teams et OneDrive", Description = "Avant un nettoyage complet.", Engine = "Stop-OfficeApps", Args = new() { ["IncludeTeams"] = true, ["IncludeOneDrive"] = true }, Confirm = "Fermer Office, Teams et OneDrive sur {computer} ? Les documents non enregistrés seront perdus." },

        // Outlook
        new() { Id = "ol-wizard", Section = Outlook, Title = "Assistant : Outlook ne démarre pas", Description = "Enchaîne mode sans échec, volet, boîtes ajoutées automatiquement, réinitialisation de la configuration et identifiants. S'arrête dès qu'Outlook redémarre deux fois de suite.", LocalFile = "wizard-outlook", Flags = ActionFlags.Session | ActionFlags.NeedsUser },
        new() { Id = "ol-safe", Section = Outlook, Title = "Démarrer en mode sans échec", Description = "outlook.exe /safe : s'il démarre, un complément est en cause.", Engine = "Start-OutlookWithSwitch", Args = new() { ["Switch"] = "/safe", ["Label"] = "Mode sans échec" }, Flags = ActionFlags.Session | ActionFlags.NeedsUser },
        new() { Id = "ol-navpane", Section = Outlook, Title = "Réinitialiser le volet de navigation", Description = "outlook.exe /resetnavpane", Engine = "Start-OutlookWithSwitch", Args = new() { ["Switch"] = "/resetnavpane", ["Label"] = "Réinitialiser le volet" }, Flags = ActionFlags.Session | ActionFlags.NeedsUser },
        new() { Id = "ol-reset", Section = Outlook, Title = "Réinitialiser la configuration Outlook", Description = "Exporte puis renomme la clé 16.0\\Outlook et les dossiers AppData Outlook. Corrige « s'ouvre une fois puis plus jamais ».", Engine = "Reset-OutlookConfig", Flags = ActionFlags.NeedsUser,
            Confirm = "Réinitialiser la configuration Outlook de {user} sur {computer} ?\n\n• Fermeture d'Office\n• Clé HKU\\<SID>\\Software\\Microsoft\\Office\\16.0\\Outlook exportée puis renommée\n• Dossiers AppData\\Local et Roaming\\Microsoft\\Outlook renommés\n\nLe courrier sur le serveur, les signatures et les .pst sont conservés. Le profil sera à recréer." },
        new() { Id = "ol-mail", Section = Outlook, Title = "Panneau Courrier (profils)", Description = "Créer, supprimer ou choisir un profil Outlook, pour le compte qui exécute l'outil (ce poste).", LocalFile = "mlcfg32" },
        new() { Id = "ol-addins", Section = Outlook, Title = "Lister les compléments COM", Description = "Compléments Outlook et leur LoadBehavior.", Engine = "Show-OutlookAddins", Flags = ActionFlags.NeedsUser },
        new() { Id = "ol-files", Section = Outlook, Title = "Lister les fichiers .ost / .pst", Description = "Emplacements et tailles des fichiers de données.", Engine = "Show-OutlookDataFiles", Flags = ActionFlags.NeedsUser },
        new() { Id = "ol-scanpst", Section = Outlook, Title = "Réparer un .pst (SCANPST)", Description = "Lance l'outil de réparation des fichiers de données.", Engine = "Start-ScanPst", Flags = ActionFlags.Session, Confirm = "Fermer Office et lancer SCANPST ?" },
        new() { Id = "ol-search", Section = Outlook, Title = "État de la recherche Outlook", Description = "Service Windows Search, stratégie d'indexation, taille de l'index.", Engine = "Show-SearchStatus" },
        new() { Id = "ol-reindex", Section = Outlook, Title = "Reconstruire l'index de recherche", Description = "Efface et recrée l'index Windows Search (plusieurs heures).", Engine = "Reset-SearchIndex", Flags = ActionFlags.Admin,
            Confirm = "Reconstruire l'index de recherche sur {computer} ?\n\nLa recherche Outlook et Windows sera incomplète pendant plusieurs heures." },
        new() { Id = "ol-indexopt", Section = Outlook, Title = "Options d'indexation", Description = "Panneau de configuration > Options d'indexation (ce poste).", LocalFile = "control.exe", LocalArgs = "srchadmin.dll" },

        // Connexion et licences
        new() { Id = "lic-status", Section = Connexion, Title = "État des licences Office", Description = "OSPP.VBS /dstatus (Office en volume) et produits installés.", Engine = "Show-LicenseStatus" },
        new() { Id = "id-clear", Section = Connexion, Title = "Nettoyer les identifiants Microsoft 365", Description = "Renomme OneAuth, IdentityCache et la clé Common\\Identity ; vide le Gestionnaire d'identification (en session).", Engine = "Clear-M365Identity", Flags = ActionFlags.NeedsUser,
            Confirm = "Nettoyer le cache d'identité Microsoft 365 de {user} sur {computer} ?\n\n• Fermeture d'Office et Teams\n• Clé Common\\Identity exportée puis renommée\n• Dossiers OneAuth et IdentityCache renommés\n\nL'utilisateur devra se reconnecter à Office, Teams et OneDrive." },
        new() { Id = "lic-reset", Section = Connexion, Title = "Réinitialiser les licences Microsoft 365", Description = "Renomme la clé Common\\Licensing et le dossier Office\\Licenses.", Engine = "Reset-M365Licensing", Flags = ActionFlags.NeedsUser,
            Confirm = "Réinitialiser l'état des licences Microsoft 365 de {user} sur {computer} ?\n\nL'utilisateur devra se reconnecter dans Word." },
        new() { Id = "work-acc", Section = Connexion, Title = "Comptes professionnels (dsregcmd)", Description = "Jonction Entra ID / domaine et tenant.", Engine = "Show-WorkAccounts" },
        new() { Id = "open-work", Section = Connexion, Title = "Accès professionnel ou scolaire", Description = "Paramètres Windows (ce poste).", LocalFile = "ms-settings:workplace" },
        new() { Id = "open-cred", Section = Connexion, Title = "Gestionnaire d'identification", Description = "Panneau de configuration (ce poste).", LocalFile = "control.exe", LocalArgs = "/name Microsoft.CredentialManager" },

        // Installation
        new() { Id = "inst-list", Section = Installation, Title = "Lister les installations Office", Description = "Produits, version, canal, plateforme ; versions en double.", Engine = "Show-OfficeInstalls" },
        new() { Id = "rep-quick", Section = Installation, Title = "Réparation rapide", Description = "OfficeClickToRun.exe RepairType=QuickRepair, hors ligne.", Engine = "Start-OfficeRepair", Args = new() { ["Type"] = "QuickRepair" }, Flags = ActionFlags.Admin,
            Confirm = "Lancer une réparation rapide d'Office sur {computer} ? Les applications Office seront fermées." },
        new() { Id = "rep-full", Section = Installation, Title = "Réparation en ligne", Description = "Désinstalle et réinstalle Office depuis Internet (30 min à 1 h).", Engine = "Start-OfficeRepair", Args = new() { ["Type"] = "FullRepair" }, Flags = ActionFlags.Admin,
            Confirm = "Lancer une réparation EN LIGNE d'Office sur {computer} ?\n\nOffice est réinstallé depuis Internet (30 min à 1 h). Les applications Office seront fermées." },
        new() { Id = "upd", Section = Installation, Title = "Mettre à jour Office", Description = "OfficeC2RClient.exe /update user", Engine = "Start-OfficeUpdate", Flags = ActionFlags.Admin,
            Confirm = "Installer les mises à jour Office sur {computer} ? Les applications Office seront fermées." },
        new() { Id = "rm-sim", Section = Installation, Title = "Simuler la désinstallation complète", Description = "Liste tout ce qui serait désinstallé et supprimé, sans rien modifier.", Engine = "Remove-OfficeComplete", Args = new() { ["Simulation"] = true }, Flags = ActionFlags.Admin },
        new() { Id = "rm-real", Section = Installation, Title = "Désinstallation complète", Description = "Désinstalle tous les produits Office (Click-to-Run et MSI), puis nettoie service, tâches, dossiers, registre, raccourcis et licences.", Engine = "Remove-OfficeComplete", Flags = ActionFlags.Admin,
            Confirm = "DÉSINSTALLER COMPLÈTEMENT OFFICE sur {computer} ?\n\nToutes les versions d'Office seront désinstallées et leurs restes supprimés. Les clés de licence en volume seront retirées.\nConservés : profils Outlook, signatures, .pst/.ost, documents, OneDrive, Teams.\n\nFaites d'abord une simulation." },
        new() { Id = "gethelp", Section = Installation, Title = "Outil Microsoft (Get Help), en secours", Description = "Outil officiel de désinstallation d'Office (ce poste).", LocalFile = "https://aka.ms/SaRA-officeUninstallFromPC" },
        new() { Id = "apps", Section = Installation, Title = "Applications installées", Description = "Paramètres Windows (ce poste).", LocalFile = "ms-settings:appsfeatures" },

        // Teams et OneDrive
        new() { Id = "teams-cache", Section = Teams, Title = "Vider le cache Teams", Description = "Renomme le cache du nouveau Teams (et de l'ancien Teams s'il existe).", Engine = "Clear-TeamsCache", Flags = ActionFlags.NeedsUser,
            Confirm = "Vider le cache Teams de {user} sur {computer} ? Teams sera fermé." },
        new() { Id = "teams-reset", Section = Teams, Title = "Réinitialiser l'application Teams", Description = "Reset-AppxPackage MSTeams.", Engine = "Reset-TeamsApp", Flags = ActionFlags.Session | ActionFlags.NeedsUser,
            Confirm = "Réinitialiser l'application Teams ? L'utilisateur devra se reconnecter." },
        new() { Id = "od-reset", Section = Teams, Title = "Réinitialiser OneDrive", Description = "OneDrive.exe /reset : resynchronisation, sans supprimer les fichiers.", Engine = "Reset-OneDrive", Flags = ActionFlags.Session | ActionFlags.NeedsUser,
            Confirm = "Réinitialiser OneDrive ? Il se déconnecte puis resynchronise tout (peut être long)." },

        // WebDAV
        new() { Id = "dav-diag", Section = WebDav, Title = "Diagnostic WebDAV", Description = "WebClient, limite de taille, lecteurs montés, client Voltn, cache Office.", Engine = "Show-WebDavDiagnostic", Flags = ActionFlags.NeedsUser },
        new() { Id = "dav-cache", Section = WebDav, Title = "Vider caches et temporaires Office", Description = "OfficeFileCache renommé, Content.MSO / Content.Word vidés, temporaires Office de plus d'un jour supprimés.", Engine = "Clear-OfficeTempCache", Flags = ActionFlags.NeedsUser,
            Confirm = "Vider les caches Office de {user} sur {computer} ?\n\nIMPORTANT : faites d'abord rouvrir et enregistrer les fichiers en attente d'envoi vers le serveur." },
        new() { Id = "dav-policy", Section = WebDav, Title = "Régler le cache Office pour WebDAV", Description = "Recommandation Voltn : 2 jours de cache, suppression à la fermeture.", Engine = "Set-OfficeCachePolicy", Flags = ActionFlags.NeedsUser,
            Confirm = "Appliquer à {user} : AgeOutPolicy = 2 et DisableLongTermCaching = 1 ?" },
        new() { Id = "dav-restart", Section = WebDav, Title = "Redémarrer le service WebClient", Description = "Débloque un lecteur WebDAV figé.", Engine = "Restart-WebClientService", Flags = ActionFlags.Admin,
            Confirm = "Redémarrer le service WebClient sur {computer} ? Les lecteurs WebDAV seront coupés quelques secondes." },
        new() { Id = "dav-limit", Section = WebDav, Title = "Autoriser les fichiers WebDAV jusqu'à 4 Go", Description = "FileSizeLimitInBytes : par défaut environ 50 Mo.", Engine = "Set-WebDavSizeLimit", Flags = ActionFlags.Admin,
            Confirm = "Porter la limite des fichiers WebDAV à 4 Go sur {computer} ? WebClient sera redémarré." },
        new() { Id = "dav-trust", Section = WebDav, Title = "Approuver le serveur Voltn (macros)", Description = "Zone Intranet + emplacements approuvés Excel, Word, PowerPoint.", Engine = "Set-WebDavTrust", Flags = ActionFlags.NeedsUser,
            Inputs = new[] { new InputDef("Adresse du serveur, sans https:// (ex. monentreprise.netexplorer.pro)", "VoltnServer"), new InputDef("Lettre du lecteur Voltn (ex. V), ou vide", "VoltnLetter", optional: true) },
            Confirm = "Approuver ce serveur pour {user} ? Tout fichier qui s'y trouve pourra exécuter des macros : seulement pour le serveur de votre entreprise." },
        new() { Id = "dav-locks", Section = WebDav, Title = "Chercher les fichiers verrous ~$", Description = "Liste les verrous laissés par Office dans un dossier.", Engine = "Find-OfficeLockFiles",
            Inputs = new[] { new InputDef("Dossier à analyser (ex. V:\\ ou V:\\Comptabilité)", "LockFolder") } },
        new() { Id = "dav-locks-del", Section = WebDav, Title = "Supprimer les fichiers verrous ~$", Description = "Supprime les verrous trouvés dans le dossier.", Engine = "Find-OfficeLockFiles", AllowDelete = true,
            Inputs = new[] { new InputDef("Dossier à nettoyer", "LockFolder") },
            Confirm = "Supprimer les fichiers verrous ~$ de ce dossier ?\n\nÀ faire seulement si PERSONNE n'a ces documents ouverts." },

        // Comptes et sécurité
        new() { Id = "sec-check", Section = Comptes, Title = "Analyser un compte compromis", Description = "Transferts, règles suspectes, volume d'envoi sur 48 h.", Engine = "Test-CompromisedAccount", Flags = ActionFlags.Cloud,
            Inputs = new[] { Upn, new InputDef("Adresse de la boîte à analyser", "") } },
        new() { Id = "sec-fwd", Section = Comptes, Title = "Transferts externes (toutes les boîtes)", Description = "Transferts et règles qui envoient du courrier hors de l'entreprise.", Engine = "Find-ExternalForwarding", Flags = ActionFlags.Cloud, Inputs = new[] { Upn } },
        new() { Id = "sec-leave", Section = Comptes, Title = "Départ d'un utilisateur", Description = "Boîte partagée, accès pour le repreneur, réponse automatique, retrait de ses droits sur les autres boîtes.", Engine = "Invoke-UserDeparture", Flags = ActionFlags.Cloud,
            Inputs = new[] { Upn, new InputDef("Adresse de l'utilisateur qui part", ""), new InputDef("Adresse du repreneur, ou vide", "", optional: true), new InputDef("Message de réponse automatique, ou vide", "", "Je ne fais plus partie de l'entreprise. Merci de contacter l'accueil.", optional: true) },
            Confirm = "Lancer le départ de cet utilisateur ?\n\n• Conversion en boîte partagée\n• Accès pour le repreneur (sans ajout automatique)\n• Réponse automatique\n• Retrait de ses droits sur les autres boîtes\n\nPuis, dans le centre d'administration : bloquer la connexion, révoquer les sessions, retirer la licence." },
        new() { Id = "entra", Section = Comptes, Title = "Centre d'administration Entra", Description = "Bloquer la connexion, révoquer les sessions, réinitialiser la MFA.", LocalFile = "https://entra.microsoft.com" },

        // Sauvegardes
        new() { Id = "restore", Section = Sauvegardes, Title = "Restaurer la dernière sauvegarde", Description = "Annule la dernière opération de l'outil pour l'utilisateur choisi.", Engine = "Restore-LastBackup", Flags = ActionFlags.NeedsUser,
            Confirm = "Restaurer la dernière sauvegarde de {user} sur {computer} ?\n\nLes éléments recréés depuis sont renommés en .new_<date>, pas supprimés." },
    };

    public static IEnumerable<ActionDef> In(string section) => All.Where(a => a.Section == section);
    public static ActionDef Get(string id) => All.First(a => a.Id == id);
}
