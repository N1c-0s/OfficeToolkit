# Office Toolkit

Application Windows de dépannage Office pour administrateurs système : Office 2016, 2019, 2021, 2024 et Microsoft 365, Exchange Online, Teams, OneDrive et lecteurs WebDAV (Voltn / NetExplorer).

## Télécharger

Dans **Releases**, prendre `OfficeToolkit-<version>-win-x64.zip`. Il contient un seul fichier, `OfficeToolkit.exe`, autonome : rien à installer, pas besoin du runtime .NET.

Sans signature, Windows SmartScreen peut afficher au premier lancement « Windows a protégé votre ordinateur » : cliquer sur « Informations complémentaires », puis « Exécuter quand même ». Voir **Signature** plus bas.

## Ce que fait l'application

| Section | Actions |
|---|---|
| Diagnostic | Analyse du poste et de l'utilisateur : version d'Office et fin de support, versions en double, profils Outlook, fichiers .ost/.pst, WebDAV, disque. Points à corriger avec leur bouton de correction. |
| Outlook | **Assistant « Outlook ne démarre pas »** (enchaîne les étapes et s'arrête dès qu'Outlook redémarre deux fois de suite), mode sans échec, réinitialisation du volet, **réinitialisation complète de la configuration Outlook** (clé 16.0\Outlook et dossiers AppData, par `HKEY_USERS\<SID>`), compléments, fichiers de données, SCANPST, recherche Windows et index. |
| Connexion et licences | État des licences, nettoyage des identifiants Microsoft 365 (OneAuth, IdentityCache, Common\Identity, Gestionnaire d'identification), réinitialisation des licences, comptes professionnels. |
| Installation et réparation | Réparation rapide et en ligne, mise à jour, **désinstallation complète d'Office** (simulation d'abord), outil Microsoft en secours. |
| Teams et OneDrive | Cache Teams, réinitialisation de Teams et de OneDrive. |
| Fichiers et WebDAV | Diagnostic WebDAV, caches et temporaires Office, cache Office réglé comme le recommande Voltn, service WebClient, limite de 50 Mo levée à 4 Go, fichiers verrous `~$`, approbation du serveur Voltn pour les macros. |
| Comptes et sécurité | Analyse de compte compromis, transferts externes sur toutes les boîtes, assistant de départ d'un utilisateur (Exchange Online). |
| Postes distants | Liste des postes du domaine (Active Directory), état WinRM, session ouverte ; choix d'un poste comme cible de toutes les actions. Bouton **Activer WinRM (PsExec)** pour un poste où WinRM est fermé. |
| Déploiement Office | Générateur de configuration de l'Office Deployment Tool et installation sur le poste ciblé, local ou distant. |
| Rapports | Rapport HTML autonome de la session (constats, actions, journal) à joindre au ticket, ou résumé à copier. |
| Sauvegardes | Restauration de la dernière opération. |

## Principes de sécurité

- **Rien n'est supprimé sans sauvegarde** : les clés de registre sont exportées en `.reg` puis renommées en `*.old_<date>`, les dossiers sont renommés. Chaque opération écrit un `manifest.json` qui permet la restauration. Sauvegardes et journaux : `C:\OfficeToolkit` sur le poste concerné.
- **Chaque action qui modifie le poste demande une confirmation** qui dit ce qui va changer.
- L'outil travaille sur **l'utilisateur choisi** (son registre par `HKEY_USERS\<SID>`, son dossier de profil), même lancé avec un compte administrateur. Si sa session est fermée, son registre est chargé temporairement.
- Les actions marquées **« session de l'utilisateur »** (mode sans échec d'Outlook, Teams, OneDrive…) doivent être lancées dans la session Windows de l'utilisateur, sans élévation.
- La désinstallation complète retire **toutes** les versions d'Office du poste.

## Prérequis

- Windows 10 ou 11, Windows PowerShell 5.1 (présent par défaut).
- **Postes distants** : WinRM activé sur les postes (GPO « Autoriser la gestion à distance du serveur via WinRM », règle de pare-feu « Gestion à distance de Windows », service WinRM automatique) et un compte administrateur du domaine.
- **Activer WinRM (PsExec)** : `PsExec64.exe` ou `PsExec.exe`, à [télécharger chez Microsoft (Sysinternals)](https://learn.microsoft.com/sysinternals/downloads/psexec) — sa licence ne permet pas de l'intégrer à l'application. Au premier usage, l'application propose de le télécharger directement chez Microsoft (`live.sysinternals.com`) dans `%LOCALAPPDATA%\OfficeToolkit\Tools`, puis vérifie sa signature Microsoft avant chaque lancement ; elle utilise aussi un PsExec déjà présent à côté de `OfficeToolkit.exe` ou dans le PATH. Le poste doit accepter le partage `ADMIN$` (pare-feu « Partage de fichiers et d'imprimantes ») ; PsExec y lance en SYSTEM `Enable-PSRemoting -Force`, puis l'outil vérifie avec `Test-WSMan`. Votre antivirus peut bloquer PsExec.
- **Comptes et sécurité** : un compte administrateur Microsoft 365 ; le module `ExchangeOnlineManagement` est installé au premier usage s'il manque.
- **Déploiement Office** : `setup.exe` de l'[Office Deployment Tool](https://www.microsoft.com/download/details.aspx?id=49117).

## Architecture

- `src/OfficeToolkit` : application WPF .NET 8 (C#).
- `src/OfficeToolkit/Scripts` : moteur PowerShell embarqué dans l'exécutable et extrait au lancement dans `%LOCALAPPDATA%\OfficeToolkit\Scripts\<version>` :
  - `Runner.ps1` : point d'entrée, exécution locale ou à distance (`New-PSSession`, `Invoke-Command`).
  - `OfficeToolkit.Core.ps1` : toutes les actions. Les messages sortent en lignes `OTK|NIVEAU|texte`, les données en `OTK|JSON|{...}`.
  - `Remove-OfficeComplete.ps1` : désinstallation complète d'Office, utilisable seule (`-Simulation`, `-Force`, `-SkipUninstall`, `-KeepLicenses`, `-Reboot`).
- `powershell/` : version script de l'outil (interface WinForms) et lanceurs `.cmd`, pour les postes où l'on préfère un script.

## Compiler

```powershell
dotnet publish src/OfficeToolkit/OfficeToolkit.csproj -c Release -r win-x64 --self-contained true -p:PublishSingleFile=true -p:IncludeNativeLibrariesForSelfExtract=true -o publish
```

La GitHub Action `.github/workflows/build.yml` compile à chaque push sur `main` (exécutable disponible dans les artefacts du run).

Pour publier une release, au choix :

- dans GitHub : onglet **Actions** > **Build** > **Run workflow**, saisir la version (ex. `2.0.0`) ;
- ou en ligne de commande : `git tag v2.0.1` puis `git push origin v2.0.1`.

La release `Office Toolkit <version>` est créée avec `OfficeToolkit-<version>-win-x64.zip` et la version PowerShell.

## Signature

La GitHub Action signe `OfficeToolkit.exe` si deux secrets existent dans le dépôt (**Settings > Secrets and variables > Actions > New repository secret**) :

| Secret | Contenu |
|---|---|
| `SIGNING_CERT_PFX_BASE64` | Le certificat de signature de code avec sa clé privée (.pfx), encodé en Base64 |
| `SIGNING_CERT_PASSWORD` | Le mot de passe du .pfx |

Avec une autorité de certification interne (AD CS) :

1. Sur l'autorité : dupliquer le modèle **Signature de code**, autoriser l'exportation de la clé privée, publier le modèle.
2. Sur votre poste : `certmgr.msc` > Personnel > Demander un nouveau certificat > le modèle de signature de code.
3. Exporter le certificat **avec la clé privée** en .pfx, protégé par un mot de passe.
4. Encoder le fichier : `[Convert]::ToBase64String([IO.File]::ReadAllBytes("signature.pfx")) | Set-Clipboard`, puis coller dans le secret `SIGNING_CERT_PFX_BASE64`.
5. Relancer le workflow Build. Supprimer ensuite le .pfx de votre poste ou le ranger en lieu sûr.

Ce qu'apporte un certificat **interne** : éditeur connu (votre entreprise) dans la fenêtre d'élévation des postes du domaine, contrôle d'intégrité, règles AppLocker / WDAC et exclusions antivirus par éditeur. Ce qu'il n'apporte pas : la réputation SmartScreen, réservée aux certificats publics. Un `.exe` téléchargé depuis GitHub peut donc encore déclencher SmartScreen ; copié depuis un partage réseau de l'entreprise, il n'est pas marqué « provenant d'Internet » et ne le déclenche pas.

Pour supprimer aussi SmartScreen : un certificat public, par exemple **Azure Artifact Signing** (ex-Trusted Signing, ouvert aux organisations de l'Union européenne), utilisable depuis GitHub Actions.

Les secrets d'un dépôt public restent privés : ils ne s'affichent pas dans les journaux et ne sont pas transmis aux pull requests venant d'autres dépôts.
