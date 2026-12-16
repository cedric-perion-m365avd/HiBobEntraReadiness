<#
.SYNOPSIS
    Inventaire en lecture seule de Microsoft Entra ID avant une integration HiBob.

.DESCRIPTION
    Get-HiBobReadiness.ps1 mesure le point de depart d'un locataire avant la mise en
    service de l'integration native de HiBob avec Microsoft Entra. Le script :

      1. liste les taches de synchronisation des principaux de service dont le nom
         d'affichage correspond a l'expression reguliere NamePattern;
      2. liste les flux de travail de cycle de vie (Lifecycle Workflows) existants
         avec leur categorie et leur etat;
      3. mesure la couverture des attributs RH sur les comptes membres actifs
         (EmployeeId, EmployeeHireDate, EmployeeLeaveDateTime, EmployeeType,
         Department, JobTitle, OnPremisesSyncEnabled) et signale les valeurs
         EmployeeId en double.

    Aucune modification n'est faite dans Microsoft Entra : le script n'appelle que des
    cmdlets de lecture du SDK Microsoft Graph PowerShell. Les seules ecritures sont
    locales (trois fichiers CSV et un rapport HTML facultatif). Elles passent par
    ShouldProcess et respectent donc -WhatIf et -Confirm.

    Le script retourne un objet de resume dans le pipeline.

.PARAMETER NamePattern
    Expression reguliere appliquee au nom d'affichage des principaux de service pour
    choisir ceux dont les taches de synchronisation sont listees. La comparaison ne
    tient pas compte de la casse. Valeur par defaut :
    'HiBob|Workday|SuccessFactors|provisioning'.

.PARAMETER OutputFolder
    Dossier local ou les fichiers CSV et le rapport HTML sont ecrits. Le dossier est
    cree au besoin. Valeur par defaut : sous-dossier HiBobReadiness du dossier
    temporaire de l'utilisateur.

.PARAMETER HtmlReport
    Produit en plus un rapport HTML simple (rapport-hibob-readiness.html) qui contient
    le resume, les taches de synchronisation, les flux de cycle de vie et les comptes
    sans EmployeeId ou avec un EmployeeId en double.

.PARAMETER KeepConnection
    Conserve la session Microsoft Graph ouverte a la fin du script. Par defaut, le
    script appelle Disconnect-MgGraph une fois l'inventaire termine.

.EXAMPLE
    .\Get-HiBobReadiness.ps1

    Inventaire avec le motif par defaut. Les fichiers CSV sont ecrits dans le dossier
    temporaire et le resume est affiche.

.EXAMPLE
    .\Get-HiBobReadiness.ps1 -NamePattern 'HiBob' -OutputFolder 'C:\Temp\HiBob'

    Limite la recherche des taches de synchronisation aux applications dont le nom
    contient HiBob et ecrit les fichiers dans C:\Temp\HiBob.

.EXAMPLE
    .\Get-HiBobReadiness.ps1 -HtmlReport -InformationAction Continue -Verbose

    Produit aussi le rapport HTML et affiche les messages d'information et de suivi.

.EXAMPLE
    .\Get-HiBobReadiness.ps1 -WhatIf

    Lit le locataire et retourne le resume sans rien ecrire sur le disque local.

.EXAMPLE
    $resume = .\Get-HiBobReadiness.ps1 -KeepConnection
    $resume.SansEmployeeId

    Conserve le resume dans une variable et laisse la session Microsoft Graph ouverte.

.INPUTS
    Aucune. Le script n'accepte pas d'entree par le pipeline.

.OUTPUTS
    System.Management.Automation.PSCustomObject
    Objet de resume de l'inventaire.

.NOTES
    Version : 1.0.0
    Auteur  : Cedric Perion
    Modules : Microsoft.Graph.Authentication, Microsoft.Graph.Applications,
              Microsoft.Graph.Users, Microsoft.Graph.Identity.Governance (SDK 2.x)
    Permissions deleguees Microsoft Graph : Application.Read.All,
              Synchronization.Read.All, LifecycleWorkflows.Read.All, User.Read.All,
              User-LifeCycleInfo.Read.All
    Validez le script dans un locataire de test avant de l'utiliser en production.

.LINK
    https://trivium365.com/blog/hibob-microsoft-entra-preparer-attributs-rh-avant-automatiser-departs/

.LINK
    https://techcommunity.microsoft.com/blog/microsoft-entra-blog/simplify-employee-identity-lifecycle-with-hibob-and-microsoft-entra/4554510
#>

#Requires -Version 5.1
#Requires -Modules Microsoft.Graph.Authentication, Microsoft.Graph.Applications, Microsoft.Graph.Users, Microsoft.Graph.Identity.Governance

[CmdletBinding(SupportsShouldProcess = $true)]
[OutputType([pscustomobject])]
param(
    [Parameter()]
    [ValidateNotNullOrEmpty()]
    [ValidateScript({ $null = [regex]::new($_); $true })]
    [string]$NamePattern = 'HiBob|Workday|SuccessFactors|provisioning',

    [Parameter()]
    [ValidateNotNullOrEmpty()]
    [string]$OutputFolder = (Join-Path -Path ([System.IO.Path]::GetTempPath()) -ChildPath 'HiBobReadiness'),

    [Parameter()]
    [switch]$HtmlReport,

    [Parameter()]
    [switch]$KeepConnection
)

function ConvertTo-HtmlSection {
    <#
    .SYNOPSIS
        Convertit une collection en fragment HTML precede d'un titre.
    .PARAMETER Title
        Titre de la section (HTML de confiance fourni par le script).
    .PARAMETER InputObject
        Objets a convertir. Les valeurs sont encodees par ConvertTo-Html.
    .PARAMETER AsList
        Affiche les objets sous forme de liste plutot que de tableau.
    #>
    [CmdletBinding()]
    [OutputType([string])]
    param(
        [Parameter(Mandatory = $true)]
        [string]$Title,

        [Parameter()]
        [AllowEmptyCollection()]
        [object[]]$InputObject = @(),

        [Parameter()]
        [switch]$AsList
    )

    $heading = '<h2>{0}</h2>' -f $Title
    if ($InputObject.Count -eq 0) {
        return ('{0}<p>Aucune donn&eacute;e.</p>' -f $heading)
    }

    $format = if ($AsList) { 'List' } else { 'Table' }
    $fragment = $InputObject | ConvertTo-Html -As $format -Fragment | Out-String
    return ($heading + $fragment)
}

$scopes = @(
    'Application.Read.All',
    'Synchronization.Read.All',
    'LifecycleWorkflows.Read.All',
    'User.Read.All',
    'User-LifeCycleInfo.Read.All'
)

Write-Verbose -Message 'Connexion a Microsoft Graph avec des permissions deleguees en lecture seule.'
Connect-MgGraph -Scopes $scopes -NoWelcome -ErrorAction Stop

try {
    # 1. Taches de synchronisation existantes sur les applications correspondantes
    Write-Verbose -Message ("Recherche des principaux de service correspondant a '{0}'." -f $NamePattern)
    $servicePrincipals = @(
        Get-MgServicePrincipal -All -Property 'Id', 'DisplayName', 'AppId' -ErrorAction Stop |
            Where-Object -FilterScript { $_.DisplayName -match $NamePattern }
    )
    Write-Verbose -Message ("{0} principal(aux) de service correspondant(s)." -f $servicePrincipals.Count)

    $jobsReport = @(
        foreach ($sp in $servicePrincipals) {
            try {
                $jobs = @(Get-MgServicePrincipalSynchronizationJob -ServicePrincipalId $sp.Id -ErrorAction Stop)
            }
            catch {
                Write-Warning -Message ("Lecture impossible des taches de synchronisation de '{0}' : {1}" -f $sp.DisplayName, $_.Exception.Message)
                $jobs = @()
            }

            foreach ($job in $jobs) {
                [pscustomobject]@{
                    Application   = $sp.DisplayName
                    AppId         = $sp.AppId
                    JobId         = $job.Id
                    TemplateId    = $job.TemplateId
                    ScheduleState = $job.Schedule.State
                    StatusCode    = $job.Status.Code
                    LastSuccess   = $job.Status.LastSuccessfulExecution.TimeEnded
                }
            }
        }
    )

    # 2. Flux de travail de cycle de vie deja configures
    Write-Verbose -Message 'Lecture des flux de travail de cycle de vie.'
    $workflows = @(
        Get-MgIdentityGovernanceLifecycleWorkflow -All -ErrorAction Stop |
            Select-Object -Property DisplayName, Category, IsEnabled, IsSchedulingEnabled, LastModifiedDateTime
    )

    # 3. Couverture des attributs RH sur les comptes membres actifs
    Write-Verbose -Message 'Lecture des comptes actifs et de leurs attributs RH.'
    $properties = @(
        'Id', 'UserPrincipalName', 'UserType', 'EmployeeId', 'EmployeeHireDate',
        'EmployeeLeaveDateTime', 'EmployeeType', 'Department', 'JobTitle',
        'OnPremisesSyncEnabled'
    )
    $users = @(
        Get-MgUser -All -Filter 'accountEnabled eq true' -Property $properties -ErrorAction Stop |
            Where-Object -FilterScript { $_.UserType -eq 'Member' } |
            Select-Object -Property $properties
    )

    $duplicateGroups = @(
        $users |
            Where-Object -FilterScript { $_.EmployeeId } |
            Group-Object -Property EmployeeId |
            Where-Object -FilterScript { $_.Count -gt 1 }
    )
    $duplicateValues = @($duplicateGroups | ForEach-Object -Process { $_.Name })

    $userReport = @(
        foreach ($user in $users) {
            [pscustomobject]@{
                Id                    = $user.Id
                UserPrincipalName     = $user.UserPrincipalName
                UserType              = $user.UserType
                EmployeeId            = $user.EmployeeId
                EmployeeHireDate      = $user.EmployeeHireDate
                EmployeeLeaveDateTime = $user.EmployeeLeaveDateTime
                EmployeeType          = $user.EmployeeType
                Department            = $user.Department
                JobTitle              = $user.JobTitle
                OnPremisesSyncEnabled = $user.OnPremisesSyncEnabled
                EmployeeIdManquant    = -not $user.EmployeeId
                EmployeeIdEnDouble    = [bool]($user.EmployeeId -and ($duplicateValues -contains $user.EmployeeId))
            }
        }
    )

    $summary = [pscustomobject]@{
        ComptesMembresActifs          = $userReport.Count
        SynchronisesDepuisAD          = @($userReport | Where-Object -FilterScript { $_.OnPremisesSyncEnabled }).Count
        NonSynchronisesDepuisAD       = @($userReport | Where-Object -FilterScript { -not $_.OnPremisesSyncEnabled }).Count
        SansEmployeeId                = @($userReport | Where-Object -FilterScript { $_.EmployeeIdManquant }).Count
        EmployeeIdEnDouble            = $duplicateGroups.Count
        ComptesAvecEmployeeIdEnDouble = @($userReport | Where-Object -FilterScript { $_.EmployeeIdEnDouble }).Count
        SansDateEmbauche              = @($userReport | Where-Object -FilterScript { -not $_.EmployeeHireDate }).Count
        SansService                   = @($userReport | Where-Object -FilterScript { -not $_.Department }).Count
        SansTitre                     = @($userReport | Where-Object -FilterScript { -not $_.JobTitle }).Count
        AvecDateDepartRenseignee      = @($userReport | Where-Object -FilterScript { $_.EmployeeLeaveDateTime }).Count
        ApplicationsCorrespondantes   = $servicePrincipals.Count
        TachesSynchronisation         = $jobsReport.Count
        FluxCycleDeVie                = $workflows.Count
        FluxCycleDeVieActives         = @($workflows | Where-Object -FilterScript { $_.IsEnabled }).Count
        DossierSortie                 = $OutputFolder
    }

    # Ecritures locales uniquement (aucune modification du locataire)
    if ($PSCmdlet.ShouldProcess($OutputFolder, 'Exporter les fichiers CSV de l''inventaire')) {
        if (-not (Test-Path -LiteralPath $OutputFolder -PathType Container)) {
            $null = New-Item -ItemType Directory -Path $OutputFolder -Force -Confirm:$false
        }

        $jobsReport | Export-Csv -LiteralPath (Join-Path -Path $OutputFolder -ChildPath 'taches-synchronisation.csv') -NoTypeInformation -Encoding utf8 -Confirm:$false
        $workflows | Export-Csv -LiteralPath (Join-Path -Path $OutputFolder -ChildPath 'flux-cycle-de-vie.csv') -NoTypeInformation -Encoding utf8 -Confirm:$false
        $userReport | Export-Csv -LiteralPath (Join-Path -Path $OutputFolder -ChildPath 'attributs-utilisateurs.csv') -NoTypeInformation -Encoding utf8 -Confirm:$false

        Write-Information -MessageData ("Fichiers CSV exportes dans {0}" -f $OutputFolder)
    }

    if ($HtmlReport) {
        $htmlPath = Join-Path -Path $OutputFolder -ChildPath 'rapport-hibob-readiness.html'
        if ($PSCmdlet.ShouldProcess($htmlPath, 'Ecrire le rapport HTML')) {
            if (-not (Test-Path -LiteralPath $OutputFolder -PathType Container)) {
                $null = New-Item -ItemType Directory -Path $OutputFolder -Force -Confirm:$false
            }

            $usersToReview = @(
                $userReport |
                    Where-Object -FilterScript { $_.EmployeeIdManquant -or $_.EmployeeIdEnDouble } |
                    Select-Object -Property UserPrincipalName, EmployeeId, Department, JobTitle, OnPremisesSyncEnabled, EmployeeIdManquant, EmployeeIdEnDouble
            )

            $head = @(
                '<meta charset="utf-8">'
                '<title>Inventaire HiBob et Microsoft Entra</title>'
                '<style>body{font-family:Segoe UI,Arial,sans-serif;margin:24px;color:#222}table{border-collapse:collapse;margin-bottom:24px}th,td{border:1px solid #ccc;padding:4px 8px;text-align:left;vertical-align:top}th{background:#f0f0f0}</style>'
            ) -join [Environment]::NewLine

            $body = @(
                '<h1>Inventaire avant l''int&eacute;gration HiBob et Microsoft Entra</h1>'
                ('<p>G&eacute;n&eacute;r&eacute; le {0}. Inventaire en lecture seule : aucune modification dans Microsoft Entra.</p>' -f (Get-Date -Format 'yyyy-MM-dd HH:mm'))
                (ConvertTo-HtmlSection -Title 'R&eacute;sum&eacute;' -InputObject @($summary) -AsList)
                (ConvertTo-HtmlSection -Title 'T&acirc;ches de synchronisation' -InputObject $jobsReport)
                (ConvertTo-HtmlSection -Title 'Flux de travail de cycle de vie' -InputObject $workflows)
                (ConvertTo-HtmlSection -Title 'Comptes sans EmployeeId ou avec un EmployeeId en double' -InputObject $usersToReview)
            )

            ConvertTo-Html -Head $head -Body $body | Out-File -LiteralPath $htmlPath -Encoding utf8 -Confirm:$false
            Write-Information -MessageData ("Rapport HTML ecrit dans {0}" -f $htmlPath)
        }
    }

    Write-Output -InputObject $summary
}
finally {
    if (-not $KeepConnection) {
        Write-Verbose -Message 'Fermeture de la session Microsoft Graph.'
        $null = Disconnect-MgGraph -ErrorAction SilentlyContinue
    }
}
