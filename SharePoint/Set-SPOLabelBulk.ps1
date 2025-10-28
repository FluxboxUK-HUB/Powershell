<#
.SYNOPSIS
    Bulk find-and-replace (or remove) retention labels across SharePoint Online document libraries.

.DESCRIPTION
    This script connects to a specified SharePoint Online site and searches document libraries
    for items with a specified retention label (compliance tag). It can either remove the label
    or replace it with another label of your choice.

    You may choose to:
      • Process only the default 'Documents' library, or
      • Process all non-hidden document libraries within the specified site.

    The script automatically handles large libraries, uses chunked processing to avoid
    throttling, and supports both simple and parameter-wrapped JSON payloads for the
    ApplyLabelOnBulkItems REST method, ensuring compatibility with all tenants.

.PARAMETER siteURL
    The full URL of the SharePoint site to connect to.

.PARAMETER clientId
    The Azure AD application client ID used for authentication.

.NOTES
    Author: Aaron (Infrastructure Engineer)
    Date Created: October 2025
    Tested with: PowerShell 7+, PnP.PowerShell 3.1.0
    Contact: aaron.smith@fluxbox.co.uk

.EXAMPLE
    PS> .\Set-SPOLabelBulk.ps1
    Prompts for site connection, target label, and replacement label.
    Finds and updates matching items across the chosen document libraries.

.LICENSE
    This program is free software: you can redistribute it and/or modify
    it under the terms of the GNU General Public License as published by
    the Free Software Foundation, either version 3 of the License, or
    (at your option) any later version.

    This program is distributed in the hope that it will be useful,
    but WITHOUT ANY WARRANTY; without even the implied warranty of
    MERCHANTABILITY or FITNESS FOR A PARTICULAR PURPOSE.  See the
    GNU General Public License for more details.

    You should have received a copy of the GNU General Public License
    along with this program.  If not, see <https://www.gnu.org/licenses/>.

#>


#Requires -Modules PnP.PowerShell
#----------------------------------------------------------[Configuration]----------------------------------------------------------
$siteURL  = "https://tenant.sharepoint.com/sites/SiteName"  # e.g., https://contoso.sharepoint.com/sites/Marketing
$clientId = "ClientID"  # Remove -ClientId if you authenticate differently
#---------------------------------------------------------[Initialisation]--------------------------------------------------------
Clear-Host

function Split-Collection {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory, ValueFromPipeline)]
        [object[]] $InputObject,
        [Parameter(Position = 0)]
        [ValidateRange(1, [int]::MaxValue)]
        [int] $ChunkSize = 5
    )
    begin { $list = [System.Collections.Generic.List[object]]::new() }
    process {
        foreach($item in $InputObject) {
            $list.Add($item)
            if($list.Count -eq $ChunkSize) {
                $PSCmdlet.WriteObject($list.ToArray())
                $list.Clear()
            }
        }
    }
    end { if($list.Count) { $PSCmdlet.WriteObject($list.ToArray()) } }
}

function Escape-Json {
    param([string]$Text)
    if ($null -eq $Text) { return "" }
    $Text = $Text -replace '\\','\\\\'
    $Text = $Text -replace '"','\"'
    $Text = $Text -replace "`r",""
    $Text = $Text -replace "`n","\n"
    return $Text
}

Write-Host "Connecting to site: $siteURL" -ForegroundColor Green
try {
    Connect-PnPOnline -Url $siteURL -Interactive -ClientId $clientId
    $ctx = Get-PnPContext
}
catch {
    Write-Host "You don't have permission to the site - $siteURL" -ForegroundColor Red
    Write-Host "Error: $($_.Exception.Message)" -ForegroundColor Red
    exit
}

#-----------------------------------------------------------[Prompts]-----------------------------------------------------------
$answer = (Read-Host "Only process the 'Documents' library? (Y/N)").Trim().ToUpperInvariant()
$documentsOnly = @('Y','YES','1','TRUE') -contains $answer

$targetTag = (Read-Host "Enter the CURRENT tag to search for (exact name)").Trim()
if ([string]::IsNullOrWhiteSpace($targetTag)) { Write-Host "A current tag is required. Exiting." -ForegroundColor Red; exit }

$newTag = Read-Host "Enter the NEW tag to apply (leave BLANK to REMOVE the tag)"
$actionText = if ($newTag) { "Replace '$targetTag' with '$newTag'" } else { "REMOVE tag '$targetTag'" }

#-----------------------------------------------------------[Discover libraries]-----------------------------------------------------------
if ($documentsOnly) {
    $libraries = @('Documents')
    Write-Host "Selected mode: Only 'Documents' library." -ForegroundColor Cyan
}
else {
    try {
        $libraries = Get-PnPList |
            Where-Object { $_.BaseTemplate -eq 101 -and -not $_.Hidden } |
            Select-Object -ExpandProperty Title
        if (-not $libraries -or $libraries.Count -eq 0) { Write-Host "No visible document libraries found on $siteURL." -ForegroundColor Yellow; exit }
        Write-Host ("Discovered {0} document libraries: {1}" -f $libraries.Count, ($libraries -join ', ')) -ForegroundColor Cyan
    }
    catch { Write-Host "Failed to enumerate libraries. Error: $($_.Exception.Message)" -ForegroundColor Red; exit }
}

Write-Host ""
Write-Host "Summary:" -ForegroundColor White
Write-Host "  Site:        $siteURL"
Write-Host "  Libraries:   $($libraries -join ', ')"
Write-Host "  Operation:   $actionText"
if ( (Read-Host "Proceed? (Y/N)").Trim().ToUpperInvariant() -notin @('Y','YES','1','TRUE') ) { Write-Host "Cancelled." ; exit }

#-----------------------------------------------------------[Execution]-----------------------------------------------------------
$endpoint = "$($ctx.Url)/_api/SP.CompliancePolicy.SPPolicyStoreProxy.ApplyLabelOnBulkItems()"
$newTagEscaped = Escape-Json $newTag
$targetTagXml = [System.Security.SecurityElement]::Escape($targetTag)

# Only needed for client-side filter branches
$fieldsToLoad = @('_ComplianceTag','FileRef','FSObjType')

foreach ($lib in $libraries) {
    try {
        Write-Host "Processing library: $lib" -ForegroundColor Green
        $documentsLib = Get-PnPList -Identity $lib -ErrorAction Stop

        # ---------- Retrieve items with the tag ----------
        $items = $null

        if ($documentsLib.ItemCount -gt 4999) {
            # Large library: full fetch with explicit fields, then filter client-side
            $items = Get-PnPListItem -List $documentsLib -PageSize 5000 -Fields $fieldsToLoad |
                     Where-Object { $_.FieldValues._ComplianceTag -eq $targetTag } |
                     Select-Object -ExpandProperty Id
        }
        else {
            # CAML branch: DO NOT combine -Query with -Fields (avoids param-set clash)
            $caml = "<View><Query><Where><Eq><FieldRef Name='_ComplianceTag' /><Value Type='Text'>$targetTagXml</Value></Eq></Where></Query></View>"
            $items = Get-PnPListItem -List $documentsLib -PageSize 5000 -Query $caml |
                     Select-Object -ExpandProperty Id

            # Fallback in case the CAML returns nothing due to view quirks
            if (-not $items -or $items.Count -eq 0) {
                $items = Get-PnPListItem -List $documentsLib -PageSize 2000 -Fields $fieldsToLoad |
                         Where-Object { $_.FieldValues._ComplianceTag -eq $targetTag } |
                         Select-Object -ExpandProperty Id
            }
        }

        if ($items -and $items.Count -gt 0) {
            Write-Host "   Found $($items.Count) item(s) with tag '$targetTag' in '$($documentsLib.Title)'." -ForegroundColor Magenta

            $items | Split-Collection -ChunkSize 200 | ForEach-Object {
                $idsChunk = $_

                # ---- Simple payload (works on most tenants) ----
                $jsonSimple = @"
{
  "blockDelete": false,
  "blockEdit": false,
  "complianceTagValue": "$newTagEscaped",
  "itemIds": [$(($idsChunk -join ","))],
  "listUrl": "$($documentsLib.RootFolder.ServerRelativeUrl)"
}
"@

                try {
                    Write-Host "     Applying change to $($idsChunk.Count) item(s)..." -ForegroundColor Yellow
                    Invoke-PnPSPRestMethod -Method Post -Url $endpoint -ContentType "application/json;odata=verbose" -Content $jsonSimple
                }
                catch {
                    if ($_.Exception.Message -match 'The parameter Members does not exist.*ApplyLabelOnBulkItems') {
                        # ---- Retry with OData 'parameters' wrapper ----
                        $jsonWrapped = @"
{
  "parameters": {
    "blockDelete": false,
    "blockEdit": false,
    "complianceTagValue": "$newTagEscaped",
    "itemIds": [$(($idsChunk -join ","))],
    "listUrl": "$($documentsLib.RootFolder.ServerRelativeUrl)"
  }
}
"@
                        Write-Host "     Retrying with OData 'parameters' wrapper..." -ForegroundColor DarkYellow
                        Invoke-PnPSPRestMethod -Method Post -Url $endpoint -ContentType "application/json;odata=verbose" -Content $jsonWrapped
                    }
                    else { throw }
                }
            }
        }
        else {
            Write-Host "   No items with tag '$targetTag' in '$($documentsLib.Title)'." -ForegroundColor DarkGray
        }
    }
    catch {
        Write-Host "Error processing library '$lib': $($_.Exception.Message)" -ForegroundColor Red
    }
}

Write-Host "Completed." -ForegroundColor Green
