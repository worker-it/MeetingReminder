# Meeting Reminder

[English](#english) | [Français](#français)

## English

Windows WPF application that monitors Microsoft 365 and Google calendars and displays persistent reminders. Closing the main window hides it in the notification area; use **Exit / Quitter** in its menu to stop the application.

### Prerequisites and build

- Windows and .NET SDK 10.0.404 (pinned in `global.json`).
- An accessible calendar source: Microsoft Graph, a configured **classic** Outlook installation, or a Microsoft or Google ICS URL.

```powershell
dotnet restore MeetingNotifier.sln
dotnet build MeetingNotifier.sln
dotnet test MeetingNotifier.sln
dotnet run --project MeetingNotifier\MeetingNotifier.csproj
dotnet publish MeetingNotifier\MeetingNotifier.csproj -c Release -r win-x64 --self-contained false
```

The publish folder contains `MeetingNotifier.exe`, whose Windows product name is **Meeting Reminder**; .NET Desktop Runtime 10 must be installed on the target machine. This repository does not include an installer. The start-with-Windows option stores the path to the current executable in `HKCU\Software\Microsoft\Windows\CurrentVersion\Run`; after moving the application, turn the option off and back on.

The dependencies are already declared. To add them to a new project:

```powershell
dotnet add MeetingNotifier\MeetingNotifier.csproj package Microsoft.Graph
dotnet add MeetingNotifier\MeetingNotifier.csproj package Microsoft.Identity.Client
dotnet add MeetingNotifier\MeetingNotifier.csproj package Microsoft.Identity.Client.Extensions.Msal
dotnet add MeetingNotifier\MeetingNotifier.csproj package CommunityToolkit.Mvvm
dotnet add MeetingNotifier\MeetingNotifier.csproj package Microsoft.Extensions.Hosting --version 10.0.0
dotnet add MeetingNotifier\MeetingNotifier.csproj package Serilog.Extensions.Logging.File
dotnet add MeetingNotifier\MeetingNotifier.csproj package Ical.Net
```

### Configuration and connection

On first launch, `%AppData%\MeetingNotifier\config.json` is created:

```json
{
  "ReminderMinutes": [15, 10, 5, 1, 0, -5],
  "PlaySound": true,
  "DarkTheme": false,
  "Language": "fr",
  "OutlookClassicEnabled": false,
  "ClientId": "",
  "TenantId": "",
  "LinksFormatVersion": 1,
  "ProtectedIcsUrl": "",
  "ProtectedGoogleIcsUrls": ""
}
```

Open **Calendar connections / Connexions des calendriers** in the main window to save Graph identifiers, ICS and Google links, and optionally enable **Use classic Outlook / Utiliser Outlook classique**. All configured sources are read independently, with no fallback order. Classic Outlook is disabled by default; enabling it may start Outlook and display its permission or configuration prompts. The application then refreshes the calendars. **Refresh / Actualiser** rereads all saved sources; it does not apply unsaved changes. To disable Graph or a group of links, clear its fields and save. Under **Settings / Configuration**, enter comma-separated reminder times in minutes, then select **Save reminders / Enregistrer les rappels**; changes apply without restarting. A positive value means minutes before the start, zero means the start, and a negative value means minutes after the start. Meetings are retrieved at most two hours in advance. Sound, Windows startup, and the light or dark theme can also be configured in this section; the theme choice persists after restarting.

Under **Settings / Configuration**, choose **English** or **Français** under **Language / Langue**. The choice is saved immediately and applied on the next launch: use **Exit / Quitter** in the notification area, then restart the application. French is the default.

The selected theme also applies to scrollbars and the title bars of the main and reminder windows. On Windows 11, title bar colors follow the application theme; on Windows 10, dark title bar rendering depends on the Windows version and settings.

Each Microsoft source and each link has an indicator: green after a successful read, red on failure, and yellow if the source is pending, not configured, or changed without being saved. Hover over or select the indicator to see its status; click it to open the logs. **Read succeeded / Lecture réussie** means the source responded, even if it returned no meetings. **Refresh / Actualiser** rereads all saved sources. Links are added or removed individually, then saved. Each section has a handle for adjusting its height with the mouse or keyboard arrow keys. The available height depends on the window and other open sections; enlarge the window for more space. Logs are also available through **Logs / Journaux** or in `%AppData%\MeetingNotifier\Logs`; protect them before sharing.

Links are masked in the interface: to replace one, select its contents with `Ctrl+A`, paste the new address, and save. In `config.json`, they are encrypted with DPAPI for the current Windows account; application and tenant IDs are not secrets and remain in plain text. Links saved by earlier versions are automatically migrated on first startup. Old copies or backups may still contain links in plain text: protect them and revoke any disclosed links. Software running under the same Windows account can access decrypted links; a configuration copied to another account or computer generally cannot be decrypted. If decryption fails, the application reports the error without replacing the configuration.

Graph is optional. To enable it, an administrator must authorize or create a Microsoft Entra ID app registration:

1. Register an application appropriate for the tenant; copy its **Application (client) ID** and **Directory (tenant) ID** into the corresponding fields under **Calendar connections / Connexions des calendriers**, then save. No client secret is required.
2. Under **Authentication**, add the **Mobile and desktop applications** platform with the redirect URI `http://localhost`, and enable public client flows if necessary.
3. Add the Microsoft Graph delegated permissions `User.Read` and `Calendars.Read` and obtain the consent required by your organization. MSAL requests and handles `offline_access` automatically.
4. After saving and verifying, select **Connect a Microsoft account / Connecter un compte Microsoft** next to Microsoft Graph if the button appears. It appears when authentication is required and disappears after sign-in; a network error does not necessarily require sign-in. Interactive authentication may be required again if your organization's policies demand it; silent renewal is not guaranteed indefinitely.

The MSAL cache is encrypted with DPAPI for the current Windows user in `%AppData%\MeetingNotifier\msal.cache`. Dismissals are stored in `state.json`, and logs in `Logs`. This data is local and may reveal meeting identifiers; protect the Windows profile and do not share these files.

#### Published ICS calendar

If your organization's policies allow it, open **Settings > Calendar > Shared calendars > Publish a calendar** in Outlook on the web or new Outlook. Choose the calendar and a permission level that includes details, publish it, and paste the **ICS** link into **Calendar connections / Connexions des calendriers**, then save. You can add multiple links, one per line. Labels and availability may vary by organization. If publishing is disabled, ask your administrator: this method does not bypass security policies.

The link must use HTTPS and respond directly without redirection; feeds requiring interactive sign-in are not supported. It must provide a calendar in ICS format: published HTML pages are not supported. Publishing may expose the calendar to anyone with the link: **treat the URL as a secret**, do not share it, and revoke or republish the calendar if it is disclosed. It is encrypted in the configuration and is not written to the logs. Microsoft may impose a feed update delay; the application cannot guarantee that changes appear immediately.

#### Google Calendar

On a computer, open [Google Calendar](https://calendar.google.com), then **Settings > Settings for my calendars > [calendar] > Integrate calendar**. Copy the **Secret address in iCal format**, paste it into the **Google Calendar / Google Agenda** field in Meeting Reminder, and save. Add one address per line for multiple calendars. Reading is independent of the Microsoft source and requires neither app registration nor OAuth sign-in.

The secret address gives calendar access to anyone who has it: do not share it; if it is disclosed, reset it in Google Calendar and replace it in MeetingNotifier. Addresses are masked in the application, encrypted in the configuration, and not logged. For some work or school accounts, the administrator may disable the secret address. Feeds are read-only and may not immediately reflect changes. See [Google Help](https://support.google.com/calendar/answer/37648?hl=en).

### Operation and limitations

- Configured Graph, classic Outlook, ICS, and Google sources are read independently and their events combined; none serves as a fallback for another. A blocked Outlook COM call times out after 20 seconds; no further Outlook read is started until it returns. **New Outlook does not expose this COM interface**.
- Graph queries all calendars accessible in the signed-in account's collection; classic Outlook queries only its default calendar; ICS and Google query their configured links. Shared calendars absent from the Graph collection are not automatically discovered; multiple Graph accounts are not supported.
- Reads repeat every 60 seconds for events starting within two hours. On failure, events previously retrieved from the affected source or link are retained until they end; the others continue to refresh. After a source is modified or disabled, its old events are removed. Check the logs and links before relying on new events. Graph requests UTC and then converts to local time; Outlook provides the Windows profile's local time. ICS dates with a recognized time zone are converted to local time; dates without a time zone are interpreted as local time. Check the Windows time zone and system clock.
- A reminder appears at each configured threshold until dismissed, without repeats between thresholds. Thresholds already passed at first load are combined into one reminder. Active reminders share one scrollable window, ordered by meeting start; a newly triggered meeting is added without opening another window. Each meeting has its own countdowns and actions. **Snooze until next reminder** removes that meeting until its exact next threshold, when it is no later than the meeting start. The **Snooze / Reporter** menu offers 1, 2, 5, 10, or 15 minutes, limited to durations that end no later than that meeting's start; the menu is unavailable if less than one minute remains or the meeting has started. Snooze takes priority over thresholds and triggers a reminder when it expires. Thresholds reached during the snooze do not trigger an additional reminder. The window closes when no reminders remain; closing it manually does not dismiss meetings. Reminders stop when the meeting ends; a meeting already in progress at startup is not retrieved. The 30-minute pause is available from the notification area icon.
- A dismissal is associated with the source identifier and the occurrence start time; moving a meeting therefore allows a new reminder. COM, Graph, ICS, and Google identifiers are not interchangeable: retrieved occurrences are deduplicated by identifier and start time within each source, but the same meeting from multiple sources may appear multiple times and produce multiple reminders.
- The Teams button opens only HTTPS links on `teams.microsoft.com` and `teams.live.com` (and their subdomains). Some sovereign clouds or third-party provider links are not supported.
- Classic Outlook may apply its regional settings and security policies to COM data. Recurring meetings are expanded within the queried window. Graph and COM access and browser launch depend on local software, permissions, and policies.

## Français

Application Windows WPF qui surveille les calendriers Microsoft 365 et Google Agenda et affiche des rappels persistants. Fermer la fenêtre principale la masque dans la zone de notification ; utilisez **Quitter / Exit** dans son menu pour arrêter l'application.

### Prérequis et compilation

- Windows, SDK .NET 10.0.404 (épinglé dans `global.json`).
- Une source de calendrier accessible : Microsoft Graph, Outlook **classique** configuré, ou une URL ICS Microsoft ou Google.

```powershell
dotnet restore MeetingNotifier.sln
dotnet build MeetingNotifier.sln
dotnet test MeetingNotifier.sln
dotnet run --project MeetingNotifier\MeetingNotifier.csproj
dotnet publish MeetingNotifier\MeetingNotifier.csproj -c Release -r win-x64 --self-contained false
```

Le dossier de publication contient `MeetingNotifier.exe`, dont le nom de produit Windows est **Meeting Reminder** ; .NET Desktop Runtime 10 doit être installé sur la machine cible. Ce dépôt ne contient pas d'installateur. L'option de démarrage automatique enregistre le chemin de l'exécutable courant dans `HKCU\Software\Microsoft\Windows\CurrentVersion\Run` ; après déplacement de l'application, désactivez et réactivez l'option.

Les dépendances sont déjà déclarées. Pour les ajouter à nouveau à un projet vierge :

```powershell
dotnet add MeetingNotifier\MeetingNotifier.csproj package Microsoft.Graph
dotnet add MeetingNotifier\MeetingNotifier.csproj package Microsoft.Identity.Client
dotnet add MeetingNotifier\MeetingNotifier.csproj package Microsoft.Identity.Client.Extensions.Msal
dotnet add MeetingNotifier\MeetingNotifier.csproj package CommunityToolkit.Mvvm
dotnet add MeetingNotifier\MeetingNotifier.csproj package Microsoft.Extensions.Hosting --version 10.0.0
dotnet add MeetingNotifier\MeetingNotifier.csproj package Serilog.Extensions.Logging.File
dotnet add MeetingNotifier\MeetingNotifier.csproj package Ical.Net
```

### Configuration et connexion

Au premier lancement, `%AppData%\MeetingNotifier\config.json` est créé :

```json
{
  "ReminderMinutes": [15, 10, 5, 1, 0, -5],
  "PlaySound": true,
  "DarkTheme": false,
  "Language": "fr",
  "OutlookClassicEnabled": false,
  "ClientId": "",
  "TenantId": "",
  "LinksFormatVersion": 1,
  "ProtectedIcsUrl": "",
  "ProtectedGoogleIcsUrls": ""
}
```

Ouvrez **Connexions des calendriers / Calendar connections** dans la fenêtre principale pour enregistrer les identifiants Graph, les liens ICS et Google, et activer éventuellement **Utiliser Outlook classique / Use classic Outlook**. Les sources configurées sont toutes lues indépendamment, sans ordre de repli. Outlook classique est désactivé par défaut ; l'activer peut lancer Outlook et afficher ses demandes d'autorisation ou de configuration. L'application actualise ensuite les calendriers. Le bouton **Actualiser / Refresh** relit toutes les sources enregistrées ; il ne publie pas les modifications encore non enregistrées. Pour désactiver Graph ou un groupe de liens, videz ses champs et enregistrez. Dans **Configuration / Settings**, saisissez les délais de rappel en minutes séparés par des virgules, puis cliquez sur **Enregistrer les rappels / Save reminders** ; les changements s'appliquent sans redémarrage. Une valeur positive indique les minutes avant le début, zéro le début et une valeur négative les minutes après le début. Les réunions sont recherchées au maximum deux heures à l'avance. Le son, le démarrage Windows et le thème clair ou sombre sont également réglables dans cette section ; le choix du thème est conservé au redémarrage.

Dans **Configuration / Settings**, choisissez **Français** ou **English** sous **Langue / Language**. Le choix est enregistré immédiatement et appliqué au prochain lancement : utilisez **Quitter / Exit** dans la zone de notification, puis relancez l'application. Le français est utilisé par défaut.

Le thème choisi s'applique aussi aux barres de défilement et aux barres de titre des fenêtres principales et de rappel. Sur Windows 11, les couleurs des barres de titre suivent le thème de l'application ; sur Windows 10, leur rendu sombre dépend de la version et des paramètres de Windows.

Chaque source Microsoft et chaque lien possède un voyant : vert après une lecture réussie, rouge en cas d'échec, jaune si la source est en attente, non configurée ou modifiée sans être enregistrée. Survolez ou sélectionnez le voyant pour obtenir son état ; cliquez dessus pour ouvrir les journaux. **Lecture réussie / Read succeeded** signifie que la source a répondu, même sans réunion. **Actualiser / Refresh** relit toutes les sources enregistrées. Les liens sont ajoutés ou retirés individuellement, puis enregistrés. Chaque section possède une poignée pour ajuster sa hauteur à la souris ou avec les flèches du clavier. La hauteur disponible dépend de la fenêtre et des autres sections ouvertes ; agrandissez la fenêtre pour obtenir plus d'espace. Les journaux sont aussi accessibles avec **Journaux / Logs** ou dans `%AppData%\MeetingNotifier\Logs` ; protégez-les avant de les partager.

Les liens sont masqués dans l'interface : pour en remplacer un, sélectionnez son contenu avec `Ctrl+A`, collez la nouvelle adresse et enregistrez. Dans `config.json`, ils sont chiffrés par DPAPI pour le compte Windows courant ; les identifiants d'application et de tenant ne sont pas secrets et restent en clair. Les liens enregistrés par les versions précédentes sont automatiquement migrés au premier démarrage. Les anciennes copies ou sauvegardes peuvent toujours contenir les liens en clair : protégez-les et révoquez les liens divulgués. Un logiciel exécuté sous le même compte Windows peut accéder aux liens déchiffrés ; une configuration copiée sur un autre compte ou ordinateur ne sera généralement pas déchiffrable. En cas d'échec de déchiffrement, l'application signale l'erreur sans remplacer la configuration.

Graph est facultatif. Pour l'activer, un administrateur doit autoriser ou créer une inscription d'application Microsoft Entra ID :

1. Enregistrez une application adaptée au tenant ; copiez son **Application (client) ID** et son **Directory (tenant) ID** dans les champs correspondants sous **Connexions des calendriers / Calendar connections**, puis enregistrez. Aucun secret client n'est nécessaire.
2. Dans **Authentication**, ajoutez la plateforme **Mobile and desktop applications** avec l'URI de redirection `http://localhost`, et activez les flux de client public si nécessaire.
3. Ajoutez les autorisations déléguées Microsoft Graph `User.Read` et `Calendars.Read` et obtenez le consentement requis par votre organisation. MSAL demande et gère `offline_access` automatiquement.
4. Après l'enregistrement et la vérification, cliquez sur **Connecter un compte Microsoft / Connect a Microsoft account** près de Microsoft Graph si le bouton apparaît. Il s'affiche lorsqu'une authentification est requise et disparaît après la connexion ; une erreur réseau n'exige pas nécessairement de connexion. L'authentification interactive peut être à nouveau requise si les politiques de l'organisation le demandent ; le renouvellement silencieux n'est pas garanti indéfiniment.

Le cache MSAL est chiffré par DPAPI pour l'utilisateur Windows courant dans `%AppData%\MeetingNotifier\msal.cache`. Les acquittements sont conservés dans `state.json`, et les journaux dans `Logs`. Ces données sont locales et peuvent révéler des identifiants de réunions ; protégez le profil Windows et ne partagez pas ces fichiers.

#### Calendrier ICS publié

Si les politiques de votre organisation le permettent, dans Outlook sur le Web ou le Nouvel Outlook, ouvrez **Paramètres > Calendrier > Calendriers partagés > Publier un calendrier**. Choisissez le calendrier et une autorisation incluant les détails, publiez-le et collez le lien **ICS** dans **Connexions des calendriers / Calendar connections**, puis enregistrez. Vous pouvez ajouter plusieurs liens, un par ligne. Les intitulés ou la disponibilité peuvent varier selon l'organisation. Si la publication est désactivée, demandez à votre administrateur : cette méthode ne contourne pas les politiques de sécurité.

Le lien doit utiliser HTTPS et répondre directement sans redirection ; les flux nécessitant une connexion interactive ne sont pas pris en charge. Il doit fournir un calendrier au format ICS : les pages HTML publiées ne sont pas prises en charge. La publication peut exposer le calendrier à toute personne possédant le lien : **traitez l'URL comme un secret**, ne la partagez pas et révoquez ou republiez le calendrier si elle est divulguée. Elle est chiffrée dans la configuration et n'est pas écrite dans les journaux. Le flux peut avoir un délai de mise à jour imposé par Microsoft ; l'application ne peut pas garantir qu'il reflète immédiatement les modifications.

#### Google Agenda

Sur ordinateur, ouvrez [Google Agenda](https://calendar.google.com), puis **Paramètres > Paramètres de mes agendas > [agenda] > Intégrer l'agenda**. Copiez l'**Adresse secrète au format iCal**, collez-la dans le champ **Google Agenda / Google Calendar** de Meeting Reminder et enregistrez. Ajoutez une adresse par ligne pour plusieurs agendas. La lecture est indépendante de la source Microsoft et ne nécessite pas d'inscription d'application ni de connexion OAuth.

L'adresse secrète donne accès à l'agenda à toute personne qui la possède : ne la partagez pas ; si elle est divulguée, réinitialisez-la dans Google Agenda et remplacez-la dans MeetingNotifier. Les adresses sont masquées dans l'application, chiffrées dans la configuration et ne sont pas journalisées. Pour certains comptes professionnels ou scolaires, l'administrateur peut désactiver l'adresse secrète. Les flux sont en lecture seule et peuvent ne pas refléter immédiatement les modifications. Consultez l'[aide Google](https://support.google.com/calendar/answer/37648?hl=fr).

### Fonctionnement et limites

- Les sources configurées Graph, Outlook classique, ICS et Google sont lues indépendamment et leurs événements réunis ; aucune ne sert de repli à une autre. Un appel COM Outlook bloqué dépasse le délai après 20 secondes ; aucune autre lecture Outlook n'est lancée avant son retour. **Le Nouvel Outlook n'expose pas cette interface COM**.
- Graph interroge tous les calendriers accessibles dans la collection du compte connecté ; Outlook classique interroge uniquement son calendrier par défaut ; ICS et Google interrogent leurs liens configurés. Les calendriers partagés non présents dans la collection Graph ne sont pas découverts automatiquement ; plusieurs comptes Graph ne sont pas pris en charge.
- Les lectures sont répétées toutes les 60 secondes pour les événements commençant dans les deux heures. En cas d'échec, les événements précédemment récupérés de la source ou du lien concerné sont conservés jusqu'à leur fin ; les autres continuent d'être actualisés. Après modification ou désactivation d'une source, ses anciens événements sont retirés. Vérifiez les journaux et les liens avant de compter sur les nouveaux événements. Graph demande UTC puis convertit en heure locale ; Outlook fournit l'heure locale du profil Windows. Les dates ICS avec fuseau reconnu sont converties localement ; les dates sans fuseau sont interprétées en heure locale. Vérifiez le fuseau horaire et l'heure système de Windows.
- Un rappel apparaît à chaque seuil configuré tant qu'il n'est pas acquitté, sans répétition entre les seuils. Les seuils déjà dépassés au premier chargement sont regroupés en un seul rappel. Les rappels actifs partagent une fenêtre défilante, triée selon le début des réunions ; une nouvelle réunion est ajoutée lorsqu'un rappel se déclenche, sans ouvrir de nouvelle fenêtre. Chaque réunion possède ses propres décomptes et actions. **Reporter au prochain rappel** retire cette réunion jusqu'à son prochain seuil précis, lorsqu'il est au plus tard au début de la réunion. Le menu **Reporter / Snooze** propose 1, 2, 5, 10 ou 15 minutes, limitées aux durées qui se terminent au plus tard au début de cette réunion ; le menu est indisponible s'il reste moins d'une minute ou si la réunion a commencé. Ce report prend priorité sur les seuils et déclenche un rappel à son échéance. Les seuils atteints pendant le report ne déclenchent pas de rappel supplémentaire. La fenêtre se ferme lorsqu'il ne reste aucun rappel ; sa fermeture manuelle n'acquitte pas les réunions. Les rappels cessent à la fin de la réunion ; une réunion déjà commencée au démarrage n'est pas recherchée. La pause de 30 minutes est accessible depuis l'icône de notification.
- L'acquittement est associé à l'identifiant de la source et au début de l'occurrence ; déplacer une réunion permet donc un nouveau rappel. Les identifiants COM, Graph, ICS et Google ne sont pas interchangeables : les occurrences récupérées sont dédupliquées par identifiant et début dans chaque source, mais une même réunion provenant de plusieurs sources peut apparaître plusieurs fois et produire plusieurs rappels.
- Le bouton Teams ouvre uniquement les liens HTTPS des domaines `teams.microsoft.com` et `teams.live.com` (et leurs sous-domaines). Certains clouds souverains ou liens de fournisseurs tiers ne sont pas pris en charge.
- Outlook classique peut appliquer ses paramètres régionaux et politiques de sécurité aux données COM. Les réunions récurrentes sont développées dans la fenêtre interrogée. Les accès Graph, COM et l'ouverture du navigateur dépendent des logiciels, des droits et des politiques locales.
