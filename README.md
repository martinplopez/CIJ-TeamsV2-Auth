# Configure-TeamsWebinarAuth.ps1

A readable PowerShell script that automates the Azure / scripting parts of the Microsoft Learn
article **[Authenticate Teams for webinars v2 users in Customer Insights – Journeys](https://learn.microsoft.com/en-us/dynamics365/customer-insights/journeys/teams-authentication)**.

Setting this up by hand means a lot of portal clicking and it is easy to miss a permission, forget
admin consent, or mistype the federated-credential issuer. This script does the automatable parts for
you, while keeping every name and ID as something **you fill in**, and is written to be readable even
if you don't know PowerShell well (heavy comments, numbered steps that match the article).

---

## What it does (mapped to the article)

| Article step | Done by the script? | How |
|---|---|---|
| 2. Register an app in Microsoft Entra | ✅ | `az ad app create` (+ creates the service principal) |
| 3. Enter the app ID in Dynamics → copy the *Federated Identity Credential Subject* | ❌ **manual** | The script prints the app ID and **pauses** so you can do this in Dynamics |
| 4. Configure federated credential(s) | ✅ | `az ad app federated-credential create` — looped, so you can add several |
| 5. Grant Microsoft Graph API permissions + admin consent | ✅ | `az ad app permission add` ×4, then explicit per-permission consent via Microsoft Graph (`az rest`) |
| 6. Set up the Teams Application Access Policy (AAP) | ✅ | `MicrosoftTeams` module: `Connect-MicrosoftTeams`, `New-/Grant-CsApplicationAccessPolicy` |

**Why step 3 is manual:** Dynamics only generates the *Federated Identity Credential Subject* **after**
you paste this app's ID into the Teams authentication record. So the script creates the app, shows you
the App ID, and waits while you fetch the subject value from Dynamics. You can paste **several** subjects
(for example, one per environment) and each becomes its own federated credential.

---

## Prerequisites

1. **Azure CLI (`az`)** — install from
   <https://learn.microsoft.com/cli/azure/install-azure-cli>, then sign in:
   ```powershell
   az login
   # or, to be explicit about the tenant:
   az login --tenant <your-tenant-id>
   ```
2. **PowerShell 7+** is recommended (`pwsh`). Windows PowerShell 5.1 also works.
3. **MicrosoftTeams module** (only needed for the Teams Application Access Policy step):
   ```powershell
   Install-Module MicrosoftTeams -Scope CurrentUser
   ```
   Docs: <https://learn.microsoft.com/MicrosoftTeams/teams-powershell-install>.
   The script checks for this up front and stops early if it's missing (unless you pass
   `-SkipTeamsPolicy`). It also **signs you in to Teams at the very start** (a sign-in window appears
   before anything is created), so a wrong account or missing Teams-admin rights stops the run before
   any Azure objects exist.
4. **Permissions / admin roles** — different steps need different rights:
   | Step | Who can run it |
   |---|---|
   | Create the app registration | Anyone allowed to register apps in the tenant |
   | Grant admin consent (step 5) | **Global Administrator** or **Privileged Role Administrator** |
   | Teams Application Access Policy (step 6) | **Teams administrator** |

   If you don't hold all of these, run the parts you can with the `-Skip...` switches and hand the
   rest to the right admin.

---

## Parameters

All values are parameters so you can fill them in manually. Edit the defaults at the top of the
script, or pass them on the command line.

| Parameter | Default | What it's for |
|---|---|---|
| `-AppDisplayName` | `CIJ Teams Webinars v2 Integration` | Name of the new Entra app registration (always created fresh). Example: `"Contoso CIJ Teams"`. |
| `-TenantId` | *(blank → signed-in tenant)* | The directory (tenant) ID to target. Blank uses whatever tenant you logged into. Example: `"00000000-1111-2222-3333-444444444444"`. |
| `-FicAudience` | `api://AzureADTokenExchange` | Audience for the federated credential. This is the standard value and rarely changes. |
| `-PolicyName` | `CIJ-Teams-Webinar-Policy` | Name of the Teams Application Access Policy created in step 6. |
| `-SkipPermissions` | *(off)* | Skip step 5 (API permissions + admin consent). Use if a Global Admin will do consent separately. |
| `-SkipTeamsPolicy` | *(off)* | Skip step 6 (Teams policy). Use if a Teams admin will do the AAP separately. |

---

## Example runs

Full setup with the defaults:
```powershell
pwsh -File .\Configure-TeamsWebinarAuth.ps1
```

Custom app name and an explicit tenant:
```powershell
pwsh -File .\Configure-TeamsWebinarAuth.ps1 `
    -AppDisplayName "Contoso CIJ Teams" `
    -TenantId "00000000-1111-2222-3333-444444444444"
```

Only create the app + permissions (let a Teams admin do the policy later):
```powershell
pwsh -File .\Configure-TeamsWebinarAuth.ps1 -SkipTeamsPolicy
```

---

## The manual hand-off (what happens at the pause)

When the script reaches step 4 it will:

1. Show you the **Application (client) ID**.
2. Wait while you, in **Dynamics → Settings → Event management → Teams authentication**:
   - create/save a record and paste that App ID into it,
   - refresh the page,
   - copy the **Federated Identity Credential Subject** (looks like `/eid1/c/pub/t/...`; it can take
     a minute to appear).
3. Let you paste that subject back, give the credential a name, and repeat for as many credentials as
   you need. Press **Enter** on an empty subject to finish.

The script checks that each pasted subject starts with `/eid1/c/pub/t/`. If it doesn't, it warns you
and asks again (so a wrong paste won't create a broken credential).

---

## Idempotency & re-running

- **The script always creates a new app.** Running it again makes *another* app with the same name
  (Entra allows duplicate display names), so use a distinct `-AppDisplayName` per integration if you
  want to tell them apart.
- Re-adding a permission that already exists is harmless. The service principal is only created when it
  is genuinely missing; any other error stops the script.
- Federated credential **names must be unique** on the app — give each one a distinct name.
- Creating a Teams policy with a `-PolicyName` that already exists will error; pick a new name or
  remove the old one first (`Remove-CsApplicationAccessPolicy -Identity <name>`).

---

## Verify it worked

```powershell
# App exists:
az ad app show --id <application-client-id> --output table

# The four Graph permissions are present:
az ad app permission list --id <application-client-id> --output table

# Federated credentials (check issuer / subject / audience):
az ad app federated-credential list --id <app-object-id> --output table

# Teams policy and its grant:
Get-CsApplicationAccessPolicy -Identity "CIJ-Teams-Webinar-Policy"
```

The real end-to-end test: in a Customer Insights – Journeys test environment, create a Teams webinar
v2 event and confirm a registration flows through to Teams.

---

## Notes

- **Two different IDs.** The *Application (client) ID* is what you paste into Dynamics and what the
  Teams policy uses. The *app object ID* is what the federated-credential command uses. The script
  captures and labels both so they don't get mixed up.
- **Admin consent is granted per-permission** (via Microsoft Graph) rather than with
  `az ad app permission admin-consent`. That older command often fires before the new permissions have
  propagated and consents only *some* of them; granting each one directly guarantees **all four** are
  consented. The script retries briefly to absorb the short delay before a brand-new service principal
  is usable.
- **Granting the Teams policy per user/group** instead of tenant-wide is supported by Teams; see
  [Configure an application access policy](https://learn.microsoft.com/graph/cloud-communication-online-meeting-application-access-policy).
  If you grant at the user level, do it for **every** user who creates webinars in CIJ.
