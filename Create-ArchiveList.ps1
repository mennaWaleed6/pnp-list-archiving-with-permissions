Function Create-SPOArchiveList($SourceListName, $TargetListName)
{
    # Step 1 — Check if archive list already exists
    $ExistingList = Get-PnPList -Identity $TargetListName -ErrorAction SilentlyContinue

    If ($ExistingList -ne $null)
    {
        Write-Host "Archive list '$TargetListName' already exists — skipping creation." -ForegroundColor Yellow
        Return  # stop here, don't recreate it
    }

    # Step 2 — Copy source list structure to new archive list (one line!)
    Write-Host "Creating archive list '$TargetListName' from '$SourceListName'..." -ForegroundColor Cyan
    
    Copy-PnPList -Identity $SourceListName -Title $TargetListName

    Write-Host "Archive list created successfully." -ForegroundColor Green
}