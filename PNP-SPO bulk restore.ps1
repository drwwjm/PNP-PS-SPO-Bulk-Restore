#  PNP Script for SPO bulk restore 
#  https://www.sharepointdiary.com/2018/03/connect-to-sharepoint-online-using-pnp-powershell.html



Install-Module -Name PnP.PowerShell -Scope CurrentUser -Force

Import-Module PnP.PowerShell

Register-PnPEntraIDAppForInteractiveLogin -ApplicationName "PnP PowerShell" -SharePointDelegatePermissions "AllSites.FullControl" -Tenant <tenant.onmicrosoft.com>

$SiteURL = "https://domain.sharepoint.com/sites/SITENAME"

Connect-PnPOnline -Url $SiteURL -Interactive -ClientId "XXXXXXXX-XXXX-XXXX-XXXX-XXXXXXXXXXXX"

# Get deleted items from considering the date of deletion, original path, user who triggered the deletion
$items = Get-PnPRecycleBinItem | Where-Object {
     $_.DeletedDate -ge [datetime]"2026-03-01T00:00:00" -and
     $_.DeletedDate -le [datetime]"2026-05-14T23:59:59" -and
     $_.DirName -like "*Shared Documents*" -and
     $_.DeletedByEmail -like "*UPN*"
}
#Display all items by name, time and filepath
$items | Select Title, DeletedDate, DirName

#Display total items only
$items.Count


#restore all selected items to the original file path
$i = 0
$total = $items.Count
$items | ForEach-Object {
     $i++
     Write-Progress -Activity "Restoring items" -Status "$i of $total" -PercentComplete (($i / $total) * 100)
     Restore-PnPRecycleBinItem -Identity $_ -Force
}






#target folder if needed to be restored in a different folder

$targetFolder = "/sites/TestSharepointSite/TestLibrary/Restored"

$i = 0
$total = $items.Count

foreach ($item in $items) {
    $i++
    Write-Progress -Activity "Restoring and moving items" `
        -Status "$i of $total" `
        -PercentComplete (($i / $total) * 100)

    try {
        $fileName = $item.LeafName
        $sourcePath = "/$($item.DirName)/$fileName"
        $destinationPath = "$targetFolder/$fileName"

        Restore-PnPRecycleBinItem -Identity $item.Id -Force

	#checks is the targeted folder exists; if not, create a new folder
        $folderCheck = Get-PnPFolder -Url "TestLibrary/Restored" -ErrorAction SilentlyContinue
        if (-not $folderCheck) {
            Add-PnPFolder -Name "Restored" -Folder "TestLibrary"
        }

        $maxRetries = 5
        $retry = 0
        $success = $false

        while (-not $success -and $retry -lt $maxRetries) {
            try {
                Move-PnPFile -ServerRelativeUrl $sourcePath `
                             -TargetUrl $destinationPath `
                             -Force `
                             -ErrorAction Stop

                $success = $true
            }
            catch {
                $retry++
            }
        }

        if (-not $success) {
            throw "Move failed after retries"
        }
    }
    catch {
        Write-Warning " Failed: $($item.LeafName)"
        Write-Warning $_.Exception.Message
    }
}


