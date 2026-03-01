# ──────────────────────────────────────────────────────────────
# Copy-Permissions.ps1
# Reusable function: copies item-level permissions from a
# source list item to a target (archive) list item using
# Set-PnPListItemPermission.
# ──────────────────────────────────────────────────────────────

Function Copy-SPOItemPermissions($SourceItem, $TargetItem, $TargetListName)
{
    Try {
        # Check whether the source item has unique (broken-inheritance) permissions
        $HasUniquePermissions = Get-PnPProperty -ClientObject $SourceItem -Property "HasUniqueRoleAssignments"

        If (-not $HasUniquePermissions)
        {
            # Source item inherits from its parent list — nothing to copy
            Write-Host "  Item ID $($SourceItem.Id): inherits permissions — skipped." -ForegroundColor DarkGray
            Return
        }

        Write-Host "  Item ID $($SourceItem.Id): copying unique permissions..." -ForegroundColor Cyan

        # Load role assignments on the source item
        Get-PnPProperty -ClientObject $SourceItem -Property RoleAssignments | Out-Null

        # Track whether we have already broken inheritance on the target item
        [bool]$FirstAssignment = $true

        Foreach ($RoleAssignment in $SourceItem.RoleAssignments)
        {
            # Load the member and role-definition details
            Get-PnPProperty -ClientObject $RoleAssignment -Property RoleDefinitionBindings, Member | Out-Null

            # Collect meaningful role names (skip "Limited Access")
            $RoleNames = $RoleAssignment.RoleDefinitionBindings |
                         Select-Object -ExpandProperty Name |
                         Where-Object { $_ -ne "Limited Access" }

            If (-not $RoleNames -or $RoleNames.Count -eq 0) { Continue }

            $PrincipalType = $RoleAssignment.Member.PrincipalType

            # ── FIX: resolve the correct identifier for the principal ──
            $PrincipalLogin = $RoleAssignment.Member.LoginName  # fallback

            If ($PrincipalType -ne "SharePointGroup")
            {
                Get-PnPProperty -ClientObject $RoleAssignment.Member -Property "Email" | Out-Null

                If (-not [string]::IsNullOrEmpty($RoleAssignment.Member.Email))
                {
                    $PrincipalLogin = $RoleAssignment.Member.Email
                }
            }
            # ──────────────────────────────────────────────────────────

            Foreach ($RoleName in $RoleNames)
            {
                # Build common parameters
                $Params = @{
                    List         = $TargetListName
                    Identity     = $TargetItem.Id
                    AddRole      = $RoleName
                    SystemUpdate = $true
                }

                # On the very first assignment, use -ClearExisting to break
                # inheritance AND remove the default permissions
                If ($FirstAssignment)
                {
                    $Params["ClearExisting"] = $true
                    $FirstAssignment = $false
                }

                # Apply permission for Group or User
                If ($PrincipalType -eq "SharePointGroup")
                {
                    Set-PnPListItemPermission @Params -Group $RoleAssignment.Member.LoginName
                    Write-Host "    + Group '$($RoleAssignment.Member.LoginName)' → $RoleName" -ForegroundColor Green
                }
                Else
                {
                    Set-PnPListItemPermission @Params -User $PrincipalLogin
                    Write-Host "    + User  '$PrincipalLogin' → $RoleName" -ForegroundColor Green
                }
            }
        }

        Write-Host "  Item ID $($SourceItem.Id): permissions copied successfully." -ForegroundColor Green
    }
    Catch {
        Write-Host -f Red "  Error copying permissions for Item ID $($SourceItem.Id): $($_.Exception.Message)"
    }
}