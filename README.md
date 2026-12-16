# HiBobEntraReadiness

Inventaire en lecture seule de Microsoft Entra ID à faire avant la mise en service de l’intégration native de HiBob avec Microsoft Entra.

## À quoi sert l’outil

Le script `Get-HiBobReadiness.ps1` mesure votre point de départ avant qu’un changement dans HiBob puisse créer, modifier ou désactiver des comptes. Il lit trois éléments dans votre locataire :

1. les tâches de synchronisation existantes sur les applications d’entreprise dont le nom correspond à un motif (par défaut HiBob, Workday, SuccessFactors ou provisioning) ;
2. les flux de travail de cycle de vie (Lifecycle Workflows) déjà présents avec leur catégorie et leur état ;
3. la couverture des attributs RH sur les comptes membres actifs : identifiant d’employé, date d’embauche, date de départ, type d’employé, service, titre et synchronisation avec Active Directory.

Il signale aussi les identifiants d’employé en double. Il retourne un objet de résumé, écrit trois fichiers CSV et produit sur demande un rapport HTML simple.

## Pourquoi maintenant

Microsoft a annoncé le 14 septembre 2026 la disponibilité générale de l’intégration native de HiBob avec Microsoft Entra. HiBob Marketplace propose deux intégrations :

- Windows Server Active Directory (Hybrid) pour les employés qui ont encore besoin d’une identité dans un annuaire local ; les changements configurés passent par le provisionnement infonuagique de Microsoft Entra et par l’agent de provisionnement Microsoft Entra ;
- Microsoft Entra ID pour les identités gérées directement dans le nuage.

Selon Microsoft, HiBob envoie les données pertinentes à Microsoft Entra lorsqu’une fiche d’employé change. Entra applique ensuite les correspondances d’attributs et les règles d’étendue configurées par l’équipe TI. Microsoft Entra ID Governance peut enfin déclencher des flux de travail de cycle de vie, attribuer des accès de base avec la gestion des droits d’utilisation et lancer des révisions d’accès. Un changement de statut d’emploi peut ainsi lancer la désactivation d’un compte.

Le rapprochement entre une fiche HiBob et un compte existant dépend de l’attribut retenu dans vos correspondances. Si cet attribut est vide ou en double, ce rapprochement ne sera pas fiable. Ce point relève de l’analyse de l’article : le billet de Microsoft ne décrit pas ce comportement. Il justifie toutefois un inventaire avant d’activer quoi que ce soit.

Le résumé aide à répondre à trois questions :

- `SansEmployeeId` et `EmployeeIdEnDouble` montrent si un rapprochement fondé sur l’identifiant d’employé est réaliste ;
- `SynchronisesDepuisAD` indique si l’intégration hybride correspond à votre situation ;
- le fichier des flux de cycle de vie signale les flux de départ déjà actifs qui pourraient se superposer aux nouveaux déclencheurs.

## Prérequis

- PowerShell 7 recommandé ; le script déclare Windows PowerShell 5.1 comme version minimale.
- SDK Microsoft Graph PowerShell en version 2.x avec les modules suivants :
  - Microsoft.Graph.Authentication
  - Microsoft.Graph.Applications
  - Microsoft.Graph.Users
  - Microsoft.Graph.Identity.Governance
- Permissions déléguées Microsoft Graph demandées à la connexion :
  - `Application.Read.All` pour lire les principaux de service ;
  - `Synchronization.Read.All` pour lire les tâches de synchronisation ;
  - `LifecycleWorkflows.Read.All` pour lire les flux de travail de cycle de vie ;
  - `User.Read.All` pour lire les comptes et leurs attributs ;
  - `User-LifeCycleInfo.Read.All` pour lire la date de départ (`EmployeeLeaveDateTime`).
- Consentement administrateur accordé une première fois pour ces étendues.
- Rôle : un rôle en lecture comme Lecteur général (Global Reader) devrait couvrir ces lectures. Vérifiez le rôle minimal indiqué dans la documentation de chaque API Microsoft Graph avant de l’attribuer.

## Installation

1. Installez les modules du SDK Microsoft Graph PowerShell s’ils sont absents :

   ```powershell
   Install-Module -Name Microsoft.Graph.Authentication, Microsoft.Graph.Applications, Microsoft.Graph.Users, Microsoft.Graph.Identity.Governance -Scope CurrentUser
   ```

2. Téléchargez ou clonez ce dépôt.
3. Si le fichier a été téléchargé depuis Internet, débloquez le script :

   ```powershell
   Unblock-File -Path .\Get-HiBobReadiness.ps1
   ```

4. Consultez l’aide intégrée :

   ```powershell
   Get-Help .\Get-HiBobReadiness.ps1 -Full
   ```

## Paramètres

| Paramètre | Rôle | Valeur par défaut |
| --- | --- | --- |
| `NamePattern` | Expression régulière appliquée au nom d’affichage des principaux de service | `HiBob\|Workday\|SuccessFactors\|provisioning` |
| `OutputFolder` | Dossier local des fichiers CSV et du rapport HTML | sous-dossier `HiBobReadiness` du dossier temporaire |
| `HtmlReport` | Produit aussi un rapport HTML | désactivé |
| `KeepConnection` | Laisse la session Microsoft Graph ouverte à la fin | désactivé |

Le script accepte aussi les paramètres communs comme `-Verbose` ou `-InformationAction`. Il prend en charge `-WhatIf` et `-Confirm`.

## Exemples d’utilisation

Inventaire avec le motif par défaut :

```powershell
.\Get-HiBobReadiness.ps1
```

Recherche limitée aux applications HiBob avec un dossier de sortie choisi :

```powershell
.\Get-HiBobReadiness.ps1 -NamePattern 'HiBob' -OutputFolder 'C:\Temp\HiBob'
```

Rapport HTML avec messages d’information et de suivi :

```powershell
.\Get-HiBobReadiness.ps1 -HtmlReport -InformationAction Continue -Verbose
```

Lecture du locataire sans aucune écriture sur le disque local :

```powershell
.\Get-HiBobReadiness.ps1 -WhatIf
```

Résumé conservé dans une variable pour un traitement ultérieur :

```powershell
$resume = .\Get-HiBobReadiness.ps1 -KeepConnection
$resume | Format-List
```

## Fichiers produits

- `taches-synchronisation.csv` : application, AppId, identifiant de la tâche, modèle, état de la planification, code d’état et dernière exécution réussie ;
- `flux-cycle-de-vie.csv` : nom, catégorie, activation, activation de la planification et date de dernière modification ;
- `attributs-utilisateurs.csv` : attributs RH des comptes membres actifs avec les colonnes calculées `EmployeeIdManquant` et `EmployeeIdEnDouble` ;
- `rapport-hibob-readiness.html` avec `-HtmlReport` : résumé, tâches, flux et comptes sans identifiant d’employé ou avec un identifiant en double.

## Lecture seule, -WhatIf et absence de -Apply

L’outil ne modifie aucun objet dans Microsoft Entra. Il n’appelle que des cmdlets de lecture du SDK Microsoft Graph :

- `Get-MgServicePrincipal`
- `Get-MgServicePrincipalSynchronizationJob`
- `Get-MgIdentityGovernanceLifecycleWorkflow`
- `Get-MgUser`

Il n’a donc pas de paramètre `-Apply`. Les seules écritures sont locales : le dossier de sortie, les fichiers CSV et le rapport HTML passent par ShouldProcess. Avec `-WhatIf`, le script lit le locataire et retourne le résumé sans rien écrire sur le disque.

## Exemple de sortie

L’exemple suivant est fictif. Les valeurs sont inventées pour illustrer le format et ne proviennent d’aucune exécution.

```text
ComptesMembresActifs          : 412
SynchronisesDepuisAD          : 365
NonSynchronisesDepuisAD       : 47
SansEmployeeId                : 58
EmployeeIdEnDouble            : 3
ComptesAvecEmployeeIdEnDouble : 6
SansDateEmbauche              : 121
SansService                   : 34
SansTitre                     : 29
AvecDateDepartRenseignee      : 4
ApplicationsCorrespondantes   : 2
TachesSynchronisation         : 1
FluxCycleDeVie                : 3
FluxCycleDeVieActives         : 2
DossierSortie                 : C:\Temp\HiBob
```

## Limites connues

- Le script lit seulement Microsoft Entra ID : il ne voit ni les comptes Active Directory jamais synchronisés ni les données HiBob.
- Le filtre sur le nom des applications reste une heuristique. Une tâche de provisionnement portée par une application nommée autrement ne sera pas listée.
- Il ne vérifie pas l’agent de provisionnement Microsoft Entra.
- Il ne lit pas les correspondances d’attributs ni les règles d’étendue des tâches : il ne dit pas quel attribut sert réellement au rapprochement.
- Seuls les comptes activés de type Member sont analysés. Les invités et les comptes désactivés sont exclus.
- La détection des identifiants d’employé en double ne tient pas compte de la casse.
- Un fichier CSV peut être vide ou absent lorsque la section correspondante ne contient aucune ligne.
- Par défaut, le script ferme la session Microsoft Graph à la fin, même si elle était ouverte avant son lancement. Utilisez `-KeepConnection` pour la conserver.
- Le billet de Microsoft ne détaille ni les licences exactes, ni la liste des attributs transmis, ni la fréquence de provisionnement, ni le comportement en cas de conflit. Consultez les guides Microsoft Learn cités plus bas avant de fixer un calendrier avec les RH.
- Ni le script de l’article ni cette version n’ont été exécutés lors de leur préparation. Validez l’outil dans un locataire de test avant de l’utiliser en production.

## Article et sources

- Article : [HiBob et Microsoft Entra : préparer les attributs RH avant d’automatiser les départs](https://trivium365.com/blog/hibob-microsoft-entra-preparer-attributs-rh-avant-automatiser-departs/)
- Source Microsoft : [Simplify Employee Identity Lifecycle with HiBob and Microsoft Entra](https://techcommunity.microsoft.com/blog/microsoft-entra-blog/simplify-employee-identity-lifecycle-with-hibob-and-microsoft-entra/4554510), Udi Milo, blog Microsoft Entra, 14 septembre 2026
- Ressources Microsoft Learn citées par ce billet : « Configure HiBob to Active Directory hybrid user provisioning » et la documentation Microsoft Entra ID Governance

## Licence

Distribué sous licence MIT. Voir le fichier `LICENSE`.


## Démonstration en vidéo

https://www.youtube.com/watch?v=k4UxGuzk0G8
