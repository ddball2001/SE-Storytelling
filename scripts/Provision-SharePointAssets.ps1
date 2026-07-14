<#
.SYNOPSIS
  Creates the SharePoint list and video library the SE Storytelling Intake web part expects,
  matching the schema in README.md and SUBMISSION_LIST_FIELDS in
  src/webparts/seStorytellingIntake/models/ISubmission.ts.

.DESCRIPTION
  Idempotent: safe to re-run. Existing list/library/columns are left alone; only what's missing
  gets created. Requires the PnP.PowerShell module and a SharePoint account with at least
  "Full Control" / list-creation rights on the target site.

.PARAMETER SiteUrl
  The SharePoint site to provision into, e.g. https://yourtenant.sharepoint.com/sites/SEStorytelling

.PARAMETER ListName
  Submissions list name. Must match the web part's "Submissions list name" property pane setting.

.PARAMETER LibraryName
  Video library name. Must match the web part's "Video library name" property pane setting.

.PARAMETER RestrictReadToOwnItems
  If set, enables item-level read security so one SE can't browse another SE's submission
  (List Settings -> Advanced Settings -> "Read access: Read items that were created by the user").
  Recommended -- see README.md.

.EXAMPLE
  ./Provision-SharePointAssets.ps1 -SiteUrl "https://yourtenant.sharepoint.com/sites/SEStorytelling" -RestrictReadToOwnItems

.NOTES
  Verified, not just written from memory: PnP.PowerShell 3.3.0 was installed locally and every
  cmdlet/parameter/enum this script uses (Add-PnPField -Choices, FieldType.Choice/Note/Boolean/
  Number/URL, ListTemplateType.GenericList/DocumentLibrary, List.ReadSecurity) was checked against
  its real signature via Get-Help and reflection. What's NOT verified is a live run against an
  actual SharePoint site -- there's no tenant connection available in the environment this was
  written in, so run it against a test site before pointing it at production. Install the module
  first if you don't have it: Install-Module PnP.PowerShell -Scope CurrentUser
#>

[CmdletBinding()]
param(
  [Parameter(Mandatory = $true)]
  [string]$SiteUrl,

  [string]$ListName = "SE Storytelling Submissions",

  [string]$LibraryName = "SE Storytelling Videos",

  [switch]$RestrictReadToOwnItems
)

$ErrorActionPreference = "Stop"

if (-not (Get-Module -ListAvailable -Name PnP.PowerShell)) {
  Write-Host "PnP.PowerShell isn't installed. Run: Install-Module PnP.PowerShell -Scope CurrentUser" -ForegroundColor Yellow
  exit 1
}

Write-Host "Connecting to $SiteUrl (a browser window will open for login)..." -ForegroundColor Cyan
Connect-PnPOnline -Url $SiteUrl -Interactive

# ---------------------------------------------------------------------------
# Video library
# ---------------------------------------------------------------------------
$library = Get-PnPList -Identity $LibraryName -ErrorAction SilentlyContinue
if (-not $library) {
  Write-Host "Creating video library '$LibraryName'..." -ForegroundColor Cyan
  New-PnPList -Title $LibraryName -Template DocumentLibrary -OnQuickLaunch | Out-Null
} else {
  Write-Host "Video library '$LibraryName' already exists -- skipping." -ForegroundColor DarkGray
}

# ---------------------------------------------------------------------------
# Submissions list
# ---------------------------------------------------------------------------
$list = Get-PnPList -Identity $ListName -ErrorAction SilentlyContinue
if (-not $list) {
  Write-Host "Creating submissions list '$ListName'..." -ForegroundColor Cyan
  New-PnPList -Title $ListName -Template GenericList -OnQuickLaunch | Out-Null
  Set-PnPField -List $ListName -Identity "Title" -Values @{ Title = "SE Name" } | Out-Null
} else {
  Write-Host "Submissions list '$ListName' already exists -- skipping creation, will still add any missing columns." -ForegroundColor DarkGray
}

function Add-FieldIfMissing {
  param(
    [string]$InternalName,
    [string]$DisplayName,
    [string]$Type,
    [string[]]$Choices,
    [string]$DefaultValue
  )

  $existing = Get-PnPField -List $ListName -Identity $InternalName -ErrorAction SilentlyContinue
  if ($existing) {
    Write-Host "  Field '$InternalName' already exists -- skipping." -ForegroundColor DarkGray
    return
  }

  Write-Host "  Adding field '$InternalName' ($Type)..." -ForegroundColor Cyan
  if ($Type -eq "Choice") {
    Add-PnPField -List $ListName -DisplayName $DisplayName -InternalName $InternalName `
      -Type Choice -Choices $Choices -AddToDefaultView | Out-Null
  } else {
    Add-PnPField -List $ListName -DisplayName $DisplayName -InternalName $InternalName `
      -Type $Type -AddToDefaultView | Out-Null
  }

  if ($DefaultValue) {
    Set-PnPField -List $ListName -Identity $InternalName -Values @{ DefaultValue = $DefaultValue } | Out-Null
  }
}

Write-Host "Ensuring submissions list columns..." -ForegroundColor Cyan

Add-FieldIfMissing -InternalName "SEEmail"    -DisplayName "SE Email"    -Type Text
Add-FieldIfMissing -InternalName "Org"        -DisplayName "Org / Region" -Type Text
Add-FieldIfMissing -InternalName "Manager"    -DisplayName "Manager"     -Type Text

Add-FieldIfMissing -InternalName "BusinessUnit" -DisplayName "Business Unit" -Type Choice `
  -Choices @("Routing", "Data Center", "Security", "Campus (Wi-Fi & Edge Switching)")

Add-FieldIfMissing -InternalName "StoryDescription" -DisplayName "Story Description" -Type Note

Add-FieldIfMissing -InternalName "Q1CustomerChallenge"        -DisplayName "Customer Challenge"        -Type Note
Add-FieldIfMissing -InternalName "Q2Context"                  -DisplayName "Industry / Context"        -Type Note
Add-FieldIfMissing -InternalName "Q3WhyNow"                   -DisplayName "Why Now"                   -Type Note
Add-FieldIfMissing -InternalName "Q4ImpactOfInaction"          -DisplayName "Impact Of Inaction"        -Type Note
Add-FieldIfMissing -InternalName "Q5SolutionNarrative"         -DisplayName "Solution Narrative"        -Type Note
Add-FieldIfMissing -InternalName "Q6BusinessOutcomes"          -DisplayName "Business Outcomes"         -Type Note
Add-FieldIfMissing -InternalName "Q7TechnicalDifferentiation"  -DisplayName "Technical Differentiation" -Type Note
Add-FieldIfMissing -InternalName "Q8CallToAction"              -DisplayName "Call To Action"            -Type Note

Add-FieldIfMissing -InternalName "DurationConfirmed" -DisplayName "Duration Confirmed" -Type Boolean
Add-FieldIfMissing -InternalName "NamingConfirmed"   -DisplayName "Naming Confirmed"   -Type Boolean
Add-FieldIfMissing -InternalName "ConsentToFeature"  -DisplayName "Consent To Feature" -Type Boolean

Add-FieldIfMissing -InternalName "VideoFileName"      -DisplayName "Video File Name"      -Type Text
Add-FieldIfMissing -InternalName "VideoUrl"           -DisplayName "Video URL"            -Type URL
Add-FieldIfMissing -InternalName "VideoLibraryItemId" -DisplayName "Video Library Item Id" -Type Number

Add-FieldIfMissing -InternalName "SubmissionStatus" -DisplayName "Submission Status" -Type Choice `
  -Choices @("Submitted", "In Review", "Judged", "Winner") -DefaultValue "Submitted"

# ---------------------------------------------------------------------------
# Optional: item-level read security (each SE can only see their own submission)
# ---------------------------------------------------------------------------
if ($RestrictReadToOwnItems) {
  Write-Host "Enabling item-level read security (read own items only)..." -ForegroundColor Cyan
  try {
    $spList = Get-PnPList -Identity $ListName
    $spList.ReadSecurity = 2
    $spList.Update()
    Invoke-PnPQuery
    Write-Host "  Done." -ForegroundColor Green
  } catch {
    Write-Host "  Couldn't set this via script ($($_.Exception.Message)). Set it manually instead: List Settings -> Advanced Settings -> 'Read access: Read items that were created by the user'." -ForegroundColor Yellow
  }
}

Write-Host ""
Write-Host "Done. In the web part's property pane, set:" -ForegroundColor Green
Write-Host "  Submissions list name : $ListName"
Write-Host "  Video library name    : $LibraryName"
