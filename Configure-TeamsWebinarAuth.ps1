<#
================================================================================
 Configure-TeamsWebinarAuth.ps1

 Automates the Azure / scripting parts of the Microsoft Learn article:
 "Authenticate Teams for webinars v2 users in Customer Insights - Journeys"
 https://learn.microsoft.com/en-us/dynamics365/customer-insights/journeys/teams-authentication

 What this script does (the numbers match the article's steps):
   2. Registers an app in Microsoft Entra (and its service principal).
   5. Adds the four Microsoft Graph permissions and grants admin consent.
   3/4. Pauses so you can paste the "Federated Identity Credential Subject"
        from Dynamics, then creates one (or several) federated credentials.
   6. Creates and grants the Teams Application Access Policy (AAP).

 What it CANNOT do (so it asks you):
   Step 3 happens inside the Dynamics (Customer Insights - Journeys) web app.
   Dynamics only shows the "Federated Identity Credential Subject" AFTER you
   paste this app's ID into it. So the script stops and waits for you to paste
   that value back. You can paste several (e.g. one per environment).

 HOW TO READ THIS SCRIPT (for people new to PowerShell):
   - The "param(...)" block at the top holds every value you can change.
     Either edit the defaults there, or pass them on the command line.
   - The work is split into numbered sections that match the article.
   - Every Azure CLI ("az ...") command has a plain-English comment above it.

 Example run:
   pwsh -File .\Configure-TeamsWebinarAuth.ps1 -AppDisplayName "Contoso CIJ Teams"
================================================================================
#>

param(
    # ---------------------------------------------------------------------------
    # Entra app registration
    # ---------------------------------------------------------------------------

    # The display name for the new app registration in Microsoft Entra.
    # A brand new app is always created. Re-running makes another app with the
    # same name (Entra allows that), so use a distinct name per integration if
    # you want to tell them apart.
    [string] $AppDisplayName = "CIJ Teams Webinars v2 Integration",

    # ---------------------------------------------------------------------------
    # Tenant
    # ---------------------------------------------------------------------------

    # Leave blank to use the tenant you are currently logged into with "az login".
    # Set it to a specific tenant (directory) ID to be explicit / to double-check.
    [string] $TenantId = "",

    # ---------------------------------------------------------------------------
    # Federated credential settings
    # ---------------------------------------------------------------------------

    # The audience for the federated credential. This is the standard value for
    # Microsoft Entra workload identity federation and normally does not change.
    [string] $FicAudience = "api://AzureADTokenExchange",

    # ---------------------------------------------------------------------------
    # Teams Application Access Policy (AAP)
    # ---------------------------------------------------------------------------

    # The name given to the Teams Application Access Policy that is created.
    [string] $PolicyName = "CIJ-Teams-Webinar-Policy",

    # ---------------------------------------------------------------------------
    # Toggles: skip a section if a different admin will handle it, or to re-run
    # only part of the script.
    # ---------------------------------------------------------------------------

    # Skip section 3 (API permissions + admin consent). Granting consent needs a
    # Global Administrator or Privileged Role Administrator.
    [switch] $SkipPermissions,

    # Skip section 5 (Teams Application Access Policy). This needs Teams admin
    # rights and the MicrosoftTeams PowerShell module.
    [switch] $SkipTeamsPolicy
)

# Stop the whole script the moment any command throws an error, instead of
# carrying on and leaving a half-finished setup behind.
$ErrorActionPreference = "Stop"

# ==============================================================================
# Small helper functions (kept short and obvious on purpose)
# ==============================================================================

# Prints a clear, coloured banner so you can follow which step is running.
function Write-Step {
    param([string] $Message)
    Write-Host ""
    Write-Host "==> $Message" -ForegroundColor Cyan
}

# Prints a friendly informational line.
function Write-Info {
    param([string] $Message)
    Write-Host "    $Message" -ForegroundColor Gray
}

# Azure CLI ("az") does not throw a PowerShell error when it fails; it just sets
# an exit code. This helper checks that exit code and stops the script with a
# readable message if the last "az" command failed.
function Assert-LastAzSucceeded {
    param([string] $What)
    if ($LASTEXITCODE -ne 0) {
        throw "Azure CLI command failed: $What (exit code $LASTEXITCODE). See the error above."
    }
}

# Sends a POST to Microsoft Graph using "az rest" (which handles the auth token
# for us). Used in step 3 to grant each permission explicitly and reliably.
#
# Why this exists: the older "az ad app permission admin-consent" often runs
# before the new permissions have propagated and ends up consenting only SOME of
# them. Granting each permission directly here avoids that race.
#
# Behaviour:
#   - The body (a hashtable) is written to a temp file to avoid fragile JSON
#     quoting on the command line.
#   - If Graph says the grant "already exists" (e.g. you re-ran the script), that
#     is treated as success.
#   - Otherwise it retries a few times with a short pause (to absorb the brief
#     delay before a brand-new service principal is usable), then fails loudly.
function Invoke-GraphPost {
    param(
        [string]    $Uri,
        [hashtable] $Body,
        [string]    $What
    )

    $maxAttempts = 5
    for ($attempt = 1; $attempt -le $maxAttempts; $attempt++) {

        $tempFile = New-TemporaryFile
        try {
            $Body | ConvertTo-Json | Set-Content -Path $tempFile -Encoding utf8

            # Run the call, capturing output + errors together so we can inspect them.
            $response = az rest --method POST --uri $Uri `
                --headers "Content-Type=application/json" `
                --body "@$($tempFile.FullName)" 2>&1 | Out-String

            if ($LASTEXITCODE -eq 0) {
                return   # Success.
            }

            # Already granted (from a previous run) - that is fine, treat as done.
            if ($response -match 'already exist' -or $response -match 'Permission being assigned already exists') {
                Write-Info "($What was already granted - skipping.)"
                return
            }

            # Not yet ready (SP still propagating): wait and try again.
            if ($attempt -lt $maxAttempts) {
                Write-Info "Grant not ready yet for $What - retrying ($attempt/$maxAttempts)..."
                Start-Sleep -Seconds ($attempt * 3)
                continue
            }

            # Out of retries - stop with the real error from Graph.
            throw "Failed to grant $What after $maxAttempts attempts.`nGraph said:`n$response"
        }
        finally {
            Remove-Item -Path $tempFile -Force -ErrorAction SilentlyContinue
        }
    }
}

# ==============================================================================
# 1. Preflight checks  -  fail early, before we create anything
# ==============================================================================
Write-Step "1. Preflight checks"

# 1a. Is the Azure CLI installed at all?
$azCommand = Get-Command "az" -ErrorAction SilentlyContinue
if (-not $azCommand) {
    throw "The Azure CLI ('az') was not found. Install it from " +
          "https://learn.microsoft.com/cli/azure/install-azure-cli and run 'az login' first."
}

# 1b. Are we logged in? "az account show" returns the signed-in account, or fails.
Write-Info "Checking that you are signed in to Azure (az login)..."
$account = az account show --output json 2>$null | ConvertFrom-Json
if (-not $account) {
    throw "You are not signed in to Azure. Run 'az login' (or 'az login --tenant <id>') and try again."
}

# 1c. Work out which tenant we are targeting.
#     If you did not pass -TenantId, we use the tenant of the signed-in account.
if ([string]::IsNullOrWhiteSpace($TenantId)) {
    $TenantId = $account.tenantId
    Write-Info "No -TenantId given. Using the signed-in tenant: $TenantId"
}
elseif ($TenantId -ne $account.tenantId) {
    # You asked for one tenant but are logged into another - stop, to avoid
    # accidentally creating the app in the wrong directory.
    throw "You passed -TenantId '$TenantId' but you are signed in to tenant " +
          "'$($account.tenantId)'. Run 'az login --tenant $TenantId' first."
}
Write-Info "Tenant: $TenantId"
Write-Info "Signed in as: $($account.user.name)"

# 1d. If we are going to create the Teams Application Access Policy, make sure the
#     MicrosoftTeams PowerShell module is installed NOW - failing here is much
#     nicer than failing after the app and credentials already exist.
if (-not $SkipTeamsPolicy) {
    Write-Info "Checking that the MicrosoftTeams PowerShell module is installed..."
    $teamsModule = Get-Module -ListAvailable -Name "MicrosoftTeams"
    if (-not $teamsModule) {
        throw "The 'MicrosoftTeams' PowerShell module is required for the Teams " +
              "Application Access Policy step but was not found.`n" +
              "Install it with:  Install-Module MicrosoftTeams -Scope CurrentUser`n" +
              "Docs: https://learn.microsoft.com/MicrosoftTeams/teams-powershell-install`n" +
              "Or re-run this script with -SkipTeamsPolicy to skip that step."
    }
    Write-Info "MicrosoftTeams module found (version $($teamsModule[0].Version))."

    # Sign in to Microsoft Teams NOW, before we create anything in Azure. If this
    # fails (wrong account, no Teams-admin rights, or you cancel the sign-in), the
    # script stops here with nothing half-created. A sign-in window may appear.
    Write-Info "Signing in to Microsoft Teams (a sign-in window may appear)..."
    Import-Module MicrosoftTeams
    Connect-MicrosoftTeams -TenantId $TenantId | Out-Null
    Write-Info "Connected to Microsoft Teams."
}

# ==============================================================================
# 2. Create the Entra app registration  -  article step 2
# ==============================================================================
Write-Step "2. Create the Entra app registration"

# Create a brand new app registration with the display name you chose.
Write-Info "Creating a new app registration named '$AppDisplayName'..."
$app = az ad app create --display-name $AppDisplayName --output json | ConvertFrom-Json
Assert-LastAzSucceeded "az ad app create"

# Two different IDs come back, and they are used in different places. We keep
# both and label them clearly so we never mix them up:
$AppClientId = $app.appId   # "Application (client) ID" - paste THIS into Dynamics, and used by Teams.
$AppObjectId = $app.id      # The directory object ID    - used by the federated-credential command.

Write-Info "Application (client) ID : $AppClientId"
Write-Info "App object ID           : $AppObjectId"

# The service principal is the app's identity inside this tenant. It is required
# both for granting admin consent and for the Teams Application Access Policy.
#
# We must NOT blindly create it and swallow every error, because that would hide
# real problems (permissions, tenant issues, throttling, auth). Instead we:
#   1. Check whether a service principal already exists ('az ad sp show').
#   2. Create it only if it is genuinely missing.
#   3. Stop loudly on any other kind of error.
Write-Info "Checking whether the app already has a service principal..."

# Run 'show' and capture its output AND any error text together (2>&1). For a
# brand new app this is expected to fail with a "does not exist" message - that
# simply means "not created yet", which is the normal case here.
$spShowOutput = az ad sp show --id $AppClientId 2>&1 | Out-String

if ($LASTEXITCODE -eq 0) {
    # Exit code 0 means the service principal already exists - nothing to do.
    Write-Info "A service principal already exists for this app."
}
elseif ($spShowOutput -match 'does not exist') {
    # The only "OK" failure: the object genuinely isn't there yet. Create it,
    # and fail loudly if that creation fails.
    Write-Info "No service principal yet - creating one..."
    az ad sp create --id $AppClientId --output none
    Assert-LastAzSucceeded "az ad sp create"
    Write-Info "Service principal created."
}
else {
    # Any other failure (permissions, tenant, throttling, auth, ...) is a real
    # problem. Stop and show what Azure said instead of guessing.
    throw "Could not check the service principal for app '$AppClientId'. " +
          "This is not a simple 'not found' error, so the script is stopping " +
          "rather than guessing.`nAzure CLI said:`n$spShowOutput"
}

# Capture the service principal's OBJECT id. Step 3 needs it to grant each
# permission (the grant is attached to this service principal).
$AppSpObjectId = az ad sp show --id $AppClientId --query id --output tsv
Assert-LastAzSucceeded "az ad sp show (object id)"
Write-Info "Service principal object ID : $AppSpObjectId"

# Show the client ID prominently: you need it for the Dynamics step coming up.
Write-Host ""
Write-Host "    -----------------------------------------------------------------" -ForegroundColor Yellow
Write-Host "    Application (client) ID:  $AppClientId" -ForegroundColor Yellow
Write-Host "    -----------------------------------------------------------------" -ForegroundColor Yellow

# ==============================================================================
# 3. Microsoft Graph API permissions + admin consent  -  article step 5
# ==============================================================================
if ($SkipPermissions) {
    Write-Step "3. API permissions + admin consent  (SKIPPED via -SkipPermissions)"
}
else {
    Write-Step "3. Add Microsoft Graph API permissions and grant admin consent"

    # Microsoft Graph always has this well-known application ID. Every permission
    # below belongs to Microsoft Graph.
    $graphAppId = "00000003-0000-0000-c000-000000000000"

    # Instead of hard-coding cryptic permission GUIDs, we look them up by their
    # readable name from Microsoft Graph itself. This keeps the script honest and
    # easy to verify against the article.
    Write-Info "Looking up the Microsoft Graph permission IDs by name..."
    $graphSp = az ad sp show --id $graphAppId --output json | ConvertFrom-Json
    Assert-LastAzSucceeded "az ad sp show (Microsoft Graph)"

    # The OBJECT id of Microsoft Graph's service principal in this tenant. Every
    # grant below points at this as the "resource" being granted access to.
    $graphSpObjectId = $graphSp.id

    # Helper: find an APPLICATION permission ("app role") GUID by its name.
    function Get-GraphAppRoleId {
        param([string] $PermissionName)
        $role = $graphSp.appRoles | Where-Object { $_.value -eq $PermissionName }
        if (-not $role) { throw "Could not find Microsoft Graph application permission '$PermissionName'." }
        return $role.id
    }

    # Helper: find a DELEGATED permission ("scope") GUID by its name.
    function Get-GraphScopeId {
        param([string] $PermissionName)
        $scope = $graphSp.oauth2PermissionScopes | Where-Object { $_.value -eq $PermissionName }
        if (-not $scope) { throw "Could not find Microsoft Graph delegated permission '$PermissionName'." }
        return $scope.id
    }

    # The article asks for these exact permissions:
    #   Application permissions ("=Role"):
    $appPermissions = @(
        @{ Name = "OnlineMeetingArtifact.Read.All";            Reason = "attendance reports" },
        @{ Name = "VirtualEventRegistration-Anon.ReadWrite.All"; Reason = "registrations" },
        @{ Name = "VirtualEvent.Read.All";                     Reason = "read webinar status" }
    )
    #   Delegated permission ("=Scope"):
    $delegatedPermissions = @(
        @{ Name = "VirtualEvent.ReadWrite"; Reason = "registrations and editing webinar records" }
    )

    # ----------------------------------------------------------------------
    # 3a. Add the permissions to the app's "Configured permissions" list.
    #     This is what shows up on the API permissions page in the portal.
    # ----------------------------------------------------------------------

    # Add each application permission, one at a time (clearer errors that way).
    foreach ($perm in $appPermissions) {
        $perm.RoleId = Get-GraphAppRoleId -PermissionName $perm.Name
        Write-Info "Adding application permission '$($perm.Name)' (for $($perm.Reason))..."
        az ad app permission add --id $AppClientId --api $graphAppId `
            --api-permissions "$($perm.RoleId)=Role" --output none
        Assert-LastAzSucceeded "az ad app permission add ($($perm.Name))"
    }

    # Add each delegated permission.
    foreach ($perm in $delegatedPermissions) {
        $perm.ScopeId = Get-GraphScopeId -PermissionName $perm.Name
        Write-Info "Adding delegated permission '$($perm.Name)' (for $($perm.Reason))..."
        az ad app permission add --id $AppClientId --api $graphAppId `
            --api-permissions "$($perm.ScopeId)=Scope" --output none
        Assert-LastAzSucceeded "az ad app permission add ($($perm.Name))"
    }

    # ----------------------------------------------------------------------
    # 3b. Grant admin consent EXPLICITLY, one permission at a time.
    #     NOTE: this needs a Global Administrator or Privileged Role Admin.
    #
    #     We do NOT use 'az ad app permission admin-consent' here: it tends to
    #     run before the new permissions have propagated and then consents only
    #     some of them. Granting each one directly via Microsoft Graph is
    #     reliable and makes sure ALL permissions are consented.
    # ----------------------------------------------------------------------
    Write-Info "Granting admin consent for each permission (needs Global/Privileged Role Admin)..."

    # Application permissions are granted as "app role assignments" on our app's
    # service principal - one assignment per permission.
    foreach ($perm in $appPermissions) {
        Write-Info "Consenting application permission '$($perm.Name)'..."
        $body = @{
            principalId = $AppSpObjectId    # our app's service principal
            resourceId  = $graphSpObjectId  # Microsoft Graph
            appRoleId   = $perm.RoleId      # the specific permission
        }
        Invoke-GraphPost `
            -Uri "https://graph.microsoft.com/v1.0/servicePrincipals/$AppSpObjectId/appRoleAssignments" `
            -Body $body `
            -What "application permission '$($perm.Name)'"
    }

    # Delegated permissions are granted as a single "OAuth2 permission grant"
    # whose scope is the space-separated list of delegated permission names.
    if ($delegatedPermissions.Count -gt 0) {
        $scopeList = ($delegatedPermissions | ForEach-Object { $_.Name }) -join " "
        Write-Info "Consenting delegated permission(s): $scopeList ..."
        $body = @{
            clientId    = $AppSpObjectId       # our app's service principal
            consentType = "AllPrincipals"      # admin consent for everyone
            resourceId  = $graphSpObjectId     # Microsoft Graph
            scope       = $scopeList           # e.g. "VirtualEvent.ReadWrite"
        }
        Invoke-GraphPost `
            -Uri "https://graph.microsoft.com/v1.0/oauth2PermissionGrants" `
            -Body $body `
            -What "delegated permission(s) '$scopeList'"
    }

    Write-Info "All permissions added and consented."
}

# ==============================================================================
# 4. Federated credentials  -  bridges article steps 3 and 4
#    This is the part the script cannot do on its own, so it pauses for you.
# ==============================================================================
Write-Step "4. Add federated credential(s) from Dynamics"

Write-Host ""
Write-Host "    ACTION NEEDED IN DYNAMICS (Customer Insights - Journeys):" -ForegroundColor Magenta
Write-Host "      1. Open  Settings > Event management > Teams authentication." -ForegroundColor Magenta
Write-Host "      2. Select '+ New record'. Give it a name and paste the App ID:" -ForegroundColor Magenta
Write-Host "             $AppClientId" -ForegroundColor Magenta
Write-Host "      3. Save the record, then refresh the page." -ForegroundColor Magenta
Write-Host "      4. Copy the 'Federated Identity Credential Subject' value" -ForegroundColor Magenta
Write-Host "         (it looks like  /eid1/c/pub/t/...  and may take a minute to appear)." -ForegroundColor Magenta
Write-Host ""
Write-Info "You can add several credentials below - for example, one per environment."
Write-Info "When you are finished, just press Enter on an empty subject to continue."

# The issuer is the same for every credential and is built from your tenant ID,
# exactly as the article specifies.
$ficIssuer = "https://login.microsoftonline.com/$TenantId/v2.0"

# We will collect a short summary of everything created, to print at the end.
$createdCredentials = @()

# Loop: keep asking for subjects until you enter an empty one.
$credentialNumber = 0
while ($true) {
    Write-Host ""
    $subject = Read-Host -Prompt "Paste a Federated Identity Credential Subject (or press Enter to finish)"

    # An empty entry means "I'm done adding credentials".
    if ([string]::IsNullOrWhiteSpace($subject)) {
        break
    }

    # Tidy up the pasted value, then sanity-check its format. A real subject from
    # Dynamics always starts with "/eid1/c/pub/t/". If it doesn't, the user likely
    # pasted the wrong field - warn and ask again (this does NOT end the loop).
    $subject = $subject.Trim()
    if (-not $subject.StartsWith("/eid1/c/pub/t/")) {
        Write-Host "    That doesn't look like a Federated Identity Credential Subject." -ForegroundColor Red
        Write-Host "    It should start with  /eid1/c/pub/t/  - please copy it again from Dynamics." -ForegroundColor Red
        continue
    }

    $credentialNumber++

    # Suggest a sensible default name, but let you choose your own.
    $defaultName = "CIJ-Teams-FederatedCredential-$credentialNumber"
    $credName = Read-Host -Prompt "Name for this credential [default: $defaultName]"
    if ([string]::IsNullOrWhiteSpace($credName)) {
        $credName = $defaultName
    }

    # Azure CLI wants the credential details as JSON. Rather than fight with
    # quoting on the command line, we build a PowerShell object, convert it to
    # JSON, and hand "az" a temporary file. The temp file is always cleaned up.
    $tempFile = New-TemporaryFile
    try {
        $ficParameters = [ordered]@{
            name        = $credName
            issuer      = $ficIssuer
            subject     = $subject
            description = "Federated credential for Customer Insights - Journeys Teams webinars."
            audiences   = @($FicAudience)
        }
        $ficParameters | ConvertTo-Json | Set-Content -Path $tempFile -Encoding utf8

        Write-Info "Creating federated credential '$credName'..."
        # Note: federated credentials are created against the app OBJECT id.
        az ad app federated-credential create --id $AppObjectId `
            --parameters "@$($tempFile.FullName)" --output none
        Assert-LastAzSucceeded "az ad app federated-credential create ($credName)"

        $createdCredentials += $credName
        Write-Info "Created '$credName'."
    }
    finally {
        # Remove the temporary JSON file whether or not the command succeeded.
        Remove-Item -Path $tempFile -Force -ErrorAction SilentlyContinue
    }
}

if ($createdCredentials.Count -eq 0) {
    Write-Info "No federated credentials were added. You can re-run this script later to add them."
}

# ==============================================================================
# 5. Teams Application Access Policy (AAP)  -  article step 6
# ==============================================================================
if ($SkipTeamsPolicy) {
    Write-Step "5. Teams Application Access Policy  (SKIPPED via -SkipTeamsPolicy)"
}
else {
    Write-Step "5. Create and grant the Teams Application Access Policy"

    # We are already signed in to Microsoft Teams from the preflight step, so we
    # go straight to creating the policy.

    # Create the policy and attach our app's client ID to it.
    Write-Info "Creating the application access policy '$PolicyName'..."
    New-CsApplicationAccessPolicy -Identity $PolicyName -AppIds $AppClientId `
        -Description "Allows Customer Insights - Journeys to access Teams webinars." | Out-Null

    # Grant the policy tenant-wide ("-Global"). The article also describes how to
    # grant it to specific users or groups instead - see the README for the link.
    Write-Info "Granting the policy across the whole tenant (-Global)..."
    Grant-CsApplicationAccessPolicy -PolicyName $PolicyName -Global

    Write-Info "Teams Application Access Policy created and granted."
}

# ==============================================================================
# 6. Summary
# ==============================================================================
Write-Step "Done - summary"

Write-Host "    Tenant ID               : $TenantId"
Write-Host "    App display name        : $($app.displayName)"
Write-Host "    Application (client) ID : $AppClientId"
Write-Host "    App object ID           : $AppObjectId"

if (-not $SkipPermissions) {
    Write-Host "    Graph permissions       : added + admin consent granted"
} else {
    Write-Host "    Graph permissions       : SKIPPED"
}

if ($createdCredentials.Count -gt 0) {
    Write-Host "    Federated credentials   : $($createdCredentials -join ', ')"
} else {
    Write-Host "    Federated credentials   : none added"
}

if (-not $SkipTeamsPolicy) {
    Write-Host "    Teams access policy     : '$PolicyName' (granted -Global)"
} else {
    Write-Host "    Teams access policy     : SKIPPED"
}

Write-Host ""
Write-Host "Remember:" -ForegroundColor Cyan
Write-Host "  - Make sure the App ID above is saved in the Dynamics Teams authentication record." -ForegroundColor Gray
Write-Host "  - If you skipped a step, hand it to the right admin or re-run with that step enabled." -ForegroundColor Gray
