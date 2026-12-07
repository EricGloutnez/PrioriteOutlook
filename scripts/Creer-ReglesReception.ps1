<#
.SYNOPSIS
    Crée, dans chaque boîte ciblée, une règle de réception par niveau de
    priorité qui applique la catégorie de couleur correspondante.

.DESCRIPTION
    Règles créées (nom → mots recherchés dans l'objet → catégorie) :
      Priorité - URGENT        URGENT + séparateur       Priorité · Urgent
      Priorité - P1            P1 + séparateur           Priorité · P1
      Priorité - P2            P2 + séparateur           Priorité · P2
      Priorité - P3            P3 + séparateur           Priorité · P3
      Priorité - INFO          INFO + séparateur         Priorité · Info
      Priorité - CONFIDENTIEL  CONFIDENTIEL + séparateur, CONFIDENTIEL
                               « CONFIDENTIEL P1 », etc.

    Séparateurs reconnus (comme dans le complément) : tiret court, long
    ou cadratin, ou deux-points, avec ou sans espace avant :
    « P1- », « P1 - », « P1– », « P1 – », « P1— », « P1 — », « P1: »,
    « P1 : ».

    Format écrit par le panneau : 🔒 CONFIDENTIEL 🟠 P1 - GP 12345 - Objet
    Un objet tapé à la main n'est jamais réécrit : la pastille et le
    cadenas ne sont pas nécessaires à la règle. Un courriel confidentiel
    reçoit deux catégories (le niveau et CONFIDENTIEL).

    Limites (les règles de réception ne savent pas chercher au début de
    l'objet seulement) : un objet qui contient « INFO: » ou « P1- »
    ailleurs qu'au début reçoit aussi la catégorie.
    À VALIDER À L'ESSAI : la recherche des séparateurs par
    SubjectContainsWords ; voir README, « À valider ».

    - Idempotent : une règle existante du même nom est mise à jour.
    - -WhatIf affiche ce qui serait fait sans rien modifier.
    - Exécuter Creer-Categories.ps1 d'abord, pour que les catégories
      existent avec leur couleur.

    Avertissement Exchange : modifier les règles par PowerShell peut
    supprimer les règles « client seulement » désactivées dans Outlook.
    Voir GUIDE-TI.md.

    Module requis : ExchangeOnlineManagement
      Install-Module ExchangeOnlineManagement -Scope CurrentUser

.PARAMETER Boites
    Adresses des boîtes ciblées.

.PARAMETER ToutesLesBoites
    Cible toutes les boîtes de type UserMailbox.

.EXAMPLE
    .\Creer-ReglesReception.ps1 -Boites eric@bonneville.ca -WhatIf
.EXAMPLE
    .\Creer-ReglesReception.ps1 -ToutesLesBoites
#>
[CmdletBinding(SupportsShouldProcess, DefaultParameterSetName = 'Liste')]
param(
    [Parameter(Mandatory, ParameterSetName = 'Liste')]
    [string[]]$Boites,

    [Parameter(Mandatory, ParameterSetName = 'Toutes')]
    [switch]$ToutesLesBoites
)

$ErrorActionPreference = 'Stop'

$Niveaux = @('URGENT', 'P1', 'P2', 'P3', 'INFO', 'CONFIDENTIEL')
$NomsCategories = @{
    'URGENT'       = 'Priorité · Urgent'
    'P1'           = 'Priorité · P1'
    'P2'           = 'Priorité · P2'
    'P3'           = 'Priorité · P3'
    'INFO'         = 'Priorité · Info'
    'CONFIDENTIEL' = 'CONFIDENTIEL'
}

# Toutes les façons d'écrire « mot + séparateur » : tiret court, long
# (U+2013) ou cadratin (U+2014), ou deux-points, avec ou sans espace avant.
$Separateurs = @('-', [string][char]0x2013, [string][char]0x2014, ':')
function Get-Variantes([string]$mot) {
    foreach ($s in $Separateurs) { "$mot$s"; "$mot $s" }
}

# Mots recherchés pour CONFIDENTIEL : suivi d'un séparateur (seul ou
# « CONFIDENTIEL-P1 »), suivi d'un niveau, suivi d'une pastille, ou
# précédé du cadenas.
$Pastilles = @(0x1F534, 0x1F7E0, 0x1F7E1, 0x1F7E2, 0x1F535) | ForEach-Object { [char]::ConvertFromUtf32($_) }
$Cadenas   = [char]::ConvertFromUtf32(0x1F512)
$MotsConfidentiel = @(Get-Variantes 'CONFIDENTIEL') +
    (@('URGENT', 'P1', 'P2', 'P3', 'INFO') | ForEach-Object { "CONFIDENTIEL $_" }) +
    ($Pastilles | ForEach-Object { "CONFIDENTIEL $_" }) +
    @("$Cadenas CONFIDENTIEL")
$PrefixeRegle = 'Priorité - '

# ---------- Journal ----------
$dossierJournal = Join-Path $PSScriptRoot 'journaux'
New-Item -ItemType Directory -Path $dossierJournal -Force -WhatIf:$false | Out-Null
$fichierJournal = Join-Path $dossierJournal ("Creer-ReglesReception_{0:yyyyMMdd_HHmmss}.log" -f (Get-Date))

function Write-Journal {
    param([string]$Message, [string]$Niveau = 'INFO')
    $ligne = '{0:yyyy-MM-dd HH:mm:ss} [{1}] {2}' -f (Get-Date), $Niveau, $Message
    Write-Host $ligne
    Add-Content -Path $fichierJournal -Value $ligne -Encoding UTF8 -WhatIf:$false
}

# ---------- Connexion ----------
Import-Module ExchangeOnlineManagement
if (-not (Get-ConnectionInformation | Where-Object { $_.State -eq 'Connected' })) {
    Write-Journal 'Connexion à Exchange Online...'
    Connect-ExchangeOnline -ShowBanner:$false
}

# ---------- Boîtes ciblées ----------
if ($ToutesLesBoites) {
    Write-Journal 'Recherche des boîtes utilisateurs...'
    $Boites = Get-EXOMailbox -RecipientTypeDetails UserMailbox -ResultSize Unlimited |
        Select-Object -ExpandProperty PrimarySmtpAddress
}
Write-Journal ("{0} boîte(s) ciblée(s)" -f $Boites.Count)

# ---------- Traitement ----------
$erreurs = 0
foreach ($boite in $Boites) {
    try {
        $regles = @(Get-InboxRule -Mailbox $boite)
        foreach ($niveau in $Niveaux) {
            $nom = "$PrefixeRegle$niveau"
            $mots = if ($niveau -eq 'CONFIDENTIEL') { $MotsConfidentiel } else { @(Get-Variantes $niveau) }
            $existante = $regles | Where-Object { $_.Name -eq $nom } | Select-Object -First 1

            if ($existante) {
                if ($PSCmdlet.ShouldProcess($boite, "Mettre à jour la règle « $nom »")) {
                    Set-InboxRule -Identity $existante.Identity `
                        -SubjectContainsWords $mots `
                        -ApplyCategory $NomsCategories[$niveau] `
                        -StopProcessingRules $false `
                        -Force -Confirm:$false
                    Write-Journal "$boite : règle « $nom » mise à jour"
                }
            }
            else {
                if ($PSCmdlet.ShouldProcess($boite, "Créer la règle « $nom »")) {
                    New-InboxRule -Mailbox $boite -Name $nom `
                        -SubjectContainsWords $mots `
                        -ApplyCategory $NomsCategories[$niveau] `
                        -StopProcessingRules $false `
                        -Force | Out-Null
                    Write-Journal "$boite : règle « $nom » créée"
                }
            }
        }
    }
    catch {
        $erreurs++
        Write-Journal "$boite : ERREUR - $($_.Exception.Message)" 'ERREUR'
    }
}

Write-Journal ("Terminé. Erreurs : {0}. Journal : {1}" -f $erreurs, $fichierJournal)
