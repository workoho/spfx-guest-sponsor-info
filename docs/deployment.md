# Deployment Guide

Initial deployment and first-time configuration reference for
SharePoint and Azure administrators.

For a quick-start overview, see the [README](../README.md).
For architecture decisions and internals, see [architecture.md](architecture.md).
For a visual system overview (including a setup checklist diagram), see
[architecture-diagram.md](architecture-diagram.md#setup--admin-roles-and-automation-recommended-path).

For day-2 operations and administration tasks (updates, map configuration,
and runtime maintenance), see [operations.md](operations.md).
For security and telemetry details, see
[security-assessment.md](security-assessment.md) and [telemetry.md](telemetry.md).

## Deployment Phases

This guide keeps the detailed instructions grouped by system, but the overall
operator flow still has three phases:

| Phase | What you finish | Typical role |
|---|---|---|
| 1 - SharePoint | Install the web part package, make the bundle reachable for guests, and confirm landing-page access | SharePoint Administrator |
| 2 - Guest Sponsor API | Run the Azure plus Microsoft Entra two-stage deployment for the Function App, EasyAuth App Registration, and Graph permissions | Azure `Owner`, or Azure `Contributor` + an access-management role (`User Access Administrator` or `Role Based Access Control Administrator`), plus required Microsoft Entra roles |
| 3 - Web part configuration | Paste the API URL and Client ID into the landing-page web part and verify the live connection | Site Owner |

If you only need one specific area, jump to the matching section below. If you
are doing a first-time rollout end to end, complete the phases in that order.

## Table of Contents

- [SharePoint Deployment](#sharepoint-deployment)
  - [Step 1 - Install the web part](#step-1---install-the-web-part)
  - [Step 2 - Make the web part accessible to guest users](#step-2---make-the-web-part-accessible-to-guest-users)
  - [Step 3 - Verify guest access to the landing page site](#step-3---verify-guest-access-to-the-landing-page-site)
  - [Step 4 - Ensure external sharing is enabled](#step-4---ensure-external-sharing-is-enabled)
- [Guest Sponsor API](#guest-sponsor-api)
  - [Step 1 - Confirm prerequisites and required roles](#step-1---confirm-prerequisites-and-required-roles)
  - [Step 2 - Run the deployment wizard](#step-2---run-the-deployment-wizard)
  - [Step 2 (Alternative) - Run from a local infra ZIP](#step-2-alternative---run-from-a-local-infra-zip)
  - [Step 3 (Optional) - Configure Flex Consumption parameters](#step-3-optional---configure-flex-consumption-parameters)
  - [Step 4 - Record the deployment outputs](#step-4---record-the-deployment-outputs)
  - [Step 5 - Configure the web part](#step-5---configure-the-web-part)
  - [Advanced scenario - Deploy from a Privileged Access Workstation (PAW)](#advanced-scenario---deploy-from-a-privileged-access-workstation-paw)
  - [Moving to the user-assigned managed identity](#moving-to-the-user-assigned-managed-identity)
- [Administration and Operations](#administration-and-operations)

---

## SharePoint Deployment

### Step 1 - Install the web part

The web part is distributed through
[GitHub Releases](https://github.com/workoho/spfx-guest-sponsor-info/releases),
not through the Microsoft commercial marketplace. For a single
step-by-step path without the alternatives below, see the
[Install page](https://guest-sponsor-info.workoho.cloud/en/install/).

### Integrity check before package upload

Verify the downloaded `.sppkg` before upload.

> **Minimum:** verify SHA256 against `checksums.txt`.
>
> **Recommended:** verify SHA256 **and** run GitHub attestation verification.

1. Download `guest-sponsor-info.sppkg` and `checksums.txt` from the same
   release page in your browser.
2. Verify SHA256 locally.

Linux/macOS:

```bash
sha256sum -c checksums.txt --ignore-missing
```

PowerShell:

```powershell
$expected = ((Select-String -Path ./checksums.txt -Pattern 'guest-sponsor-info.sppkg').Line -split ' +')[0].ToLower()
$actual = (Get-FileHash ./guest-sponsor-info.sppkg -Algorithm SHA256).Hash.ToLower()
if ($actual -ne $expected) { throw 'SHA256 mismatch for guest-sponsor-info.sppkg' }
```

Optional (stronger provenance check, requires `gh`):

```bash
gh attestation verify guest-sponsor-info.sppkg \
  --repo workoho/spfx-guest-sponsor-info
```

Checksum verification gives the same transfer/tamper detection whether files
were downloaded by browser or CLI. Attestation adds build provenance
verification on top.

#### Option A — Use a Tenant App Catalog (recommended)

Use this option unless the landing-page site must stay isolated from the
tenant App Catalog. Guests then load the bundle through the Office 365 Public
CDN ([Step 2](#step-2---make-the-web-part-accessible-to-guest-users)).

> A tenant App Catalog is *not* provisioned automatically on a fresh Microsoft
> 365 tenant. If it has not been created, open
> **SharePoint Admin Center → More features → Apps → Open** — this triggers
> automatic creation
> ([Manage apps using the Apps site](https://learn.microsoft.com/sharepoint/use-app-catalog)).

**Upload and install:**

1. Download the latest `guest-sponsor-info.sppkg` from
   [GitHub Releases](https://github.com/workoho/spfx-guest-sponsor-info/releases).
2. Open the Tenant App Catalog, upload the `.sppkg` file, and click
   **Deploy** in the dialog that appears.
3. Go to your landing site and open **Site Contents → Add an app**, find **Guest Sponsor Info** in the
   list, and click it to install the app on the site. The web part then
   appears in the page editor.

   Because this solution uses `skipFeatureDeployment: false`, the app must be
   explicitly added to each site where the web part is needed — even when
   using a Site Collection App Catalog.

   > **Updating to a new version:** Re-upload the `.sppkg` to
   > **Apps for SharePoint** and click **Deploy**. SharePoint will then show
   > an **Update** banner on the installed app in **Site Contents** — click it
   > to apply the update. If the banner does not appear, remove the app
   > (**Site Contents** → hover the app → **Remove**) and add it again via
   > **Add an app**.

The web part requests no Microsoft Graph permissions of its own — the
**SharePoint Admin Center → Advanced → API access** queue will remain empty.
All Microsoft Graph data is fetched server-side by the companion Azure
Function using its Managed Identity.

---

#### Option B — Use a Site Collection App Catalog

As an alternative to the Tenant App Catalog path, deploy the web
part bundle in a Site Collection App Catalog directly on the guest landing page
site. This bypasses the Tenant App Catalog entirely — the bundle is served from
a library the guest already has access to. No CDN configuration or separate
Everyone grant on the App Catalog is needed.

Use this option when the landing-page site must stay isolated from the tenant
App Catalog and you are prepared to manage a site-scoped deployment path.

<details>
<summary>Expand Site Collection App Catalog instructions</summary>

Enable the Site Collection App Catalog once. There is no GUI option for this
step — PowerShell is required. The executing account must satisfy **all three**
conditions below; if any is missing the command may appear to succeed but the
App Catalog will be mis-provisioned and deployments will silently fail.

**Required conditions:**

1. [**SharePoint Administrator**](https://learn.microsoft.com/sharepoint/sharepoint-admin-role)
   role in Microsoft 365. A Global Administrator satisfies this implicitly.
2. **Site Collection Administrator on the tenant-level App Catalog** site
   (typically `https://<tenant>.sharepoint.com/sites/appcatalog`).
   The SharePoint Administrator role does *not* grant this automatically.
   If needed, add your account first using
   [`Set-SPOUser`](https://learn.microsoft.com/powershell/module/sharepoint-online/set-spouser):

   ```powershell
   # SharePoint Online Management Shell:
   Set-SPOUser -Site "https://<tenant>.sharepoint.com/sites/appcatalog" `
       -LoginName "<admin@tenant.onmicrosoft.com>" `
       -IsSiteCollectionAdmin $true
   ```

3. **Site Collection Administrator on the landing-page site** itself.

> **Prerequisite — tenant App Catalog must exist first:**\
> A tenant App Catalog is *not* provisioned automatically on a fresh Microsoft
> 365 tenant. If it has not been created, open
> **SharePoint Admin Center → More features → Apps → Open** — this triggers
> automatic creation
> ([Manage apps using the Apps site](https://learn.microsoft.com/sharepoint/use-app-catalog)).
> Without it,
> [`Add-SPOSiteCollectionAppCatalog`](https://learn.microsoft.com/powershell/module/sharepoint-online/add-spositecollectionappcatalog)
> fails with a cryptic null-reference error.

On Windows, the [**SharePoint Online Management Shell**](https://learn.microsoft.com/powershell/sharepoint/sharepoint-online/connect-sharepoint-online)
is the simplest option once the `Microsoft.Online.SharePoint.PowerShell`
module is installed:

For module installation, prefer `Install-PSResource`. On Windows PowerShell
5.1, Microsoft documents that you must first update
[PowerShellGet / PSResourceGet](https://learn.microsoft.com/powershell/gallery/powershellget/install-powershellget?view=powershellget-3.x)
because `Install-PSResource` isn't available out of the box.

```powershell
# Install once:
# Install-PSResource Microsoft.Online.SharePoint.PowerShell -Repository PSGallery -Scope CurrentUser

Connect-SPOService -Url "https://<tenant>-admin.sharepoint.com"
Add-SPOSiteCollectionAppCatalog -Site "https://<tenant>.sharepoint.com/sites/<landing-site>"
```

*Cmdlet references:
[`Connect-SPOService`](https://learn.microsoft.com/powershell/module/sharepoint-online/connect-sposervice) ·
[`Add-SPOSiteCollectionAppCatalog`](https://learn.microsoft.com/powershell/module/sharepoint-online/add-spositecollectionappcatalog)*

On macOS or Linux, or on Windows when you prefer the modern cross-platform
tooling, use [PnP PowerShell](https://pnp.github.io/powershell/) in
**PowerShell 7+**. Do not use Windows PowerShell 5.1 for this path. Current
PnP PowerShell versions require you to register your own Entra app and pass
its Client ID because the built-in interactive login was removed:

```powershell
# Install once (PowerShell 7+):
# Install-PSResource PnP.PowerShell -Repository PSGallery -Scope CurrentUser

Connect-PnPOnline -Url "https://<tenant>-admin.sharepoint.com" `
    -ClientId "<your-pnp-app-client-id>" -Interactive
Add-PnPSiteCollectionAppCatalog -Site "https://<tenant>.sharepoint.com/sites/<landing-site>"
```

*Cmdlet references:
[`Connect-PnPOnline`](https://pnp.github.io/powershell/cmdlets/Connect-PnPOnline.html) ·
[`Add-PnPSiteCollectionAppCatalog`](https://pnp.github.io/powershell/cmdlets/Add-PnPSiteCollectionAppCatalog.html) ·
[register an Entra app](https://pnp.github.io/powershell/articles/registerapplication.html)*

**Upload and install:**

1. Download the latest `guest-sponsor-info.sppkg` from
   [GitHub Releases](https://github.com/workoho/spfx-guest-sponsor-info/releases).
2. Open the Site Collection App Catalog, upload the `.sppkg` file, and click
   **Deploy** in the dialog that appears.

   > **Navigation tip — use the direct URL:**\
   > The Site Collection App Catalog is a document library called
   > **Apps for SharePoint** inside the landing-page site, but there is no
   > obvious link to it in the SharePoint UI. The most reliable way to get
   > there is the direct URL:
   > `https://<tenant>.sharepoint.com/sites/<landing-site>/AppCatalog/`\
   > Alternatively: **Site Contents** (gear icon → Site contents) → scroll
   > down to find **Apps for SharePoint** → open it.

3. Go to **Site Contents → Add an app**, find **Guest Sponsor Info** in the
   list, and click it to install the app on the site. The web part then
   appears in the page editor.

   Because this solution uses `skipFeatureDeployment: false`, the app must be
   explicitly added to each site where the web part is needed — even when
   using a Site Collection App Catalog.

   > **Updating to a new version:** Re-upload the `.sppkg` to
   > **Apps for SharePoint** and click **Deploy**. SharePoint will then show
   > an **Update** banner on the installed app in **Site Contents** — click it
   > to apply the update. If the banner does not appear, remove the app
   > (**Site Contents** → hover the app → **Remove**) and add it again via
   > **Add an app**.

</details>

---

### Step 2 - Make the web part accessible to guest users

When installed via the Tenant App Catalog, the web part JavaScript
bundle is served from the Tenant App Catalog's `ClientSideAssets` library by
default. B2B guest users cannot access this library before authenticating to
the host tenant — which is not guaranteed before the page load. If guests
cannot load the bundle, the web part silently fails to render.

The web part's built-in **Guest Accessibility** diagnostics panel (property
pane) detects the current scenario and shows the result of each check with
a recommendation.

Choose **one** of the following options:

#### Option A — Enable the Office 365 Public CDN (recommended)

When the Office 365 Public CDN is enabled, SharePoint automatically replicates
web part bundles to Microsoft's edge CDN network
(`publiccdn.sharepointonline.com`), which is accessible anonymously without
any SharePoint authentication. This is the most reliable approach for guest
users and requires no per-site configuration.

**Required role:** SharePoint Administrator.

PowerShell prerequisites for the commands below:

- **Windows / SharePoint Online Management Shell:** install
  `Microsoft.Online.SharePoint.PowerShell` once.
- Prefer `Install-PSResource` for module installation. On Windows PowerShell
  5.1, first update
  [PowerShellGet / PSResourceGet](https://learn.microsoft.com/powershell/gallery/powershellget/install-powershellget?view=powershellget-3.x)
  because `Install-PSResource` isn't available out of the box.
- **PnP path:** use **PowerShell 7+** even on Windows, install
  [PnP PowerShell](https://pnp.github.io/powershell/) once, and
  [register your own Entra app](https://pnp.github.io/powershell/articles/registerapplication.html)
  because `Connect-PnPOnline -Interactive` requires a client ID.

```powershell
# SharePoint Online Management Shell (Windows):
# Install once: Install-PSResource Microsoft.Online.SharePoint.PowerShell -Repository PSGallery -Scope CurrentUser
Connect-SPOService -Url "https://<tenant>-admin.sharepoint.com"

# Enable the Public CDN:
Set-SPOTenantCdnEnabled -CdnType Public -Enable $true

# Verify the ClientSideAssets origin is included (added by default):
Get-SPOTenantCdnOrigins -CdnType Public
# Expected output includes: */CLIENTSIDEASSETS
```

If `*/CLIENTSIDEASSETS` is not listed, add it:

```powershell
Add-SPOTenantCdnOrigin -CdnType Public -OriginUrl "*/CLIENTSIDEASSETS"
```

```powershell
# PnP PowerShell (cross-platform; PowerShell 7+, also on Windows):
# Install once (PowerShell 7+): Install-PSResource PnP.PowerShell -Repository PSGallery -Scope CurrentUser
# Register once: https://pnp.github.io/powershell/articles/registerapplication.html
Connect-PnPOnline -Url "https://<tenant>-admin.sharepoint.com" `
    -ClientId "<your-pnp-app-client-id>" -Interactive
Set-PnPTenantCdnEnabled -CdnType Public -Enable $true
```

*Cmdlet references:
[`Set-SPOTenantCdnEnabled`](https://learn.microsoft.com/powershell/module/sharepoint-online/set-spotenantcdnenabled) ·
[`Get-SPOTenantCdnOrigins`](https://learn.microsoft.com/powershell/module/sharepoint-online/get-spotenantcdnorigins) ·
[`Add-SPOTenantCdnOrigin`](https://learn.microsoft.com/powershell/module/sharepoint-online/add-spotenantcdnorigin) ·
[Microsoft 365 CDN documentation](https://learn.microsoft.com/sharepoint/dev/spfx/enable-microsoft-365-content-delivery-network)*

> CDN propagation typically takes **15-30 minutes** after enabling. Once active,
> the bundle URL changes from the Tenant App Catalog to
> `publiccdn.sharepointonline.com` automatically — no reconfiguration is needed.

#### Option B — Grant Everyone read access to the Tenant App Catalog

If enabling the Public CDN is not possible in your environment, grant the
built-in **Everyone** group (`c:0(.s|true`) read access to the Tenant App
Catalog site. This allows B2B guests who have already accepted their invitation
to load the bundle directly from the App Catalog.

Use this fallback only when the Public CDN cannot be enabled in your tenant.

PowerShell prerequisites for the commands below:

- **Windows / SharePoint Online Management Shell:** install
  `Microsoft.Online.SharePoint.PowerShell` once.
- Prefer `Install-PSResource` for module installation. On Windows PowerShell
  5.1, first update
  [PowerShellGet / PSResourceGet](https://learn.microsoft.com/powershell/gallery/powershellget/install-powershellget?view=powershellget-3.x)
  because `Install-PSResource` isn't available out of the box.
- **PnP path:** use **PowerShell 7+** even on Windows, install
  [PnP PowerShell](https://pnp.github.io/powershell/) once, and
  [register your own Entra app](https://pnp.github.io/powershell/articles/registerapplication.html)
  because `Connect-PnPOnline -Interactive` requires a client ID.

<details>
<summary>Expand Tenant App Catalog permission instructions</summary>

**Required roles:** SharePoint Administrator and Site Collection Administrator
on the Tenant App Catalog site (typically
`https://<tenant>.sharepoint.com/sites/appcatalog`).

```powershell
# SharePoint Online Management Shell (Windows):
# Install once: Install-PSResource Microsoft.Online.SharePoint.PowerShell -Repository PSGallery -Scope CurrentUser
Connect-SPOService -Url "https://<tenant>-admin.sharepoint.com"
Add-SPOUser -Site "https://<tenant>.sharepoint.com/sites/appcatalog" `
    -LoginName "c:0(.s|true" -Group "App Catalog Visitors"
```

```powershell
# PnP PowerShell (cross-platform; PowerShell 7+, also on Windows):
# Install once: Install-PSResource PnP.PowerShell -Repository PSGallery -Scope CurrentUser
# Register once: https://pnp.github.io/powershell/articles/registerapplication.html
# Connect to the App Catalog site directly:
Connect-PnPOnline -Url "https://<tenant>.sharepoint.com/sites/appcatalog" `
    -ClientId "<your-pnp-app-client-id>" -Interactive
Add-PnPGroupMember -LoginName "c:0(.s|true" -Group "App Catalog Visitors"
```

*Cmdlet references:
[`Add-SPOUser`](https://learn.microsoft.com/powershell/module/sharepoint-online/add-spouser) ·
[`Add-PnPGroupMember`](https://pnp.github.io/powershell/cmdlets/Add-PnPGroupMember.html) ·
[register an Entra app](https://pnp.github.io/powershell/articles/registerapplication.html)*

> **Limitation:** This covers only guests who have already authenticated to the
> host tenant. Guests who have never visited the tenant (e.g. before accepting a
> full invitation) cannot load the bundle. The Public CDN (Option A) does not
> have this limitation.

</details>

### Step 3 - Verify guest access to the landing page site

If your landing page site is already in use, Visitor access for guests is most
likely already configured — but it's worth checking that the approach works
reliably for newly invited users. If you're setting up a fresh landing page,
use a **Communication Site** (not a Team Site): it has a clean Visitor
permission model with no attached Microsoft 365 group, which simplifies guest
access management.

Guests need at least **Read** (Visitor) permission on the landing page site
to view it. Rather than a dynamic Entra group — which can take up to 24 hours
to reflect new members, meaning freshly invited guests may see an access-denied
page until the next sync — use the built-in **Everyone** group. It covers every
authenticated user, and can also cover B2B guests once the tenant is configured
to grant the **Everyone** claim to external users.

Do not assume that external users already receive the **Everyone** claim.
Before relying on this pattern for B2B guests, explicitly set
`ShowEveryoneClaim` to `$true`:

PowerShell prerequisites for the commands below:

- **Windows / SharePoint Online Management Shell:** install
  `Microsoft.Online.SharePoint.PowerShell` once.
- Prefer `Install-PSResource` for module installation. On Windows PowerShell
  5.1, first update
  [PowerShellGet / PSResourceGet](https://learn.microsoft.com/powershell/gallery/powershellget/install-powershellget?view=powershellget-3.x)
  because `Install-PSResource` isn't available out of the box.
- **PnP path:** use **PowerShell 7+** even on Windows, install
  [PnP PowerShell](https://pnp.github.io/powershell/) once, and
  [register your own Entra app](https://pnp.github.io/powershell/articles/registerapplication.html)
  because `Connect-PnPOnline -Interactive` requires a client ID.

```powershell
# SharePoint Online Management Shell (Windows):
# Install once: Install-PSResource Microsoft.Online.SharePoint.PowerShell -Repository PSGallery -Scope CurrentUser
(Get-SPOTenant).ShowEveryoneClaim   # check current value
Set-SPOTenant -ShowEveryoneClaim $true

# PnP PowerShell (cross-platform; PowerShell 7+, also on Windows):
# Install once: Install-PSResource PnP.PowerShell -Repository PSGallery -Scope CurrentUser
# Register once: https://pnp.github.io/powershell/articles/registerapplication.html
Connect-PnPOnline -Url "https://<tenant>-admin.sharepoint.com" `
    -ClientId "<your-pnp-app-client-id>" -Interactive
(Get-PnPTenant).ShowEveryoneClaim
Set-PnPTenant -ShowEveryoneClaim $true
```

*Cmdlet references:
[`Get-SPOTenant`](https://learn.microsoft.com/powershell/module/sharepoint-online/get-spotenant) ·
[`Set-SPOTenant`](https://learn.microsoft.com/powershell/module/sharepoint-online/set-spotenant) ·
[`Get-PnPTenant`](https://pnp.github.io/powershell/cmdlets/Get-PnPTenant.html) ·
[`Set-PnPTenant`](https://pnp.github.io/powershell/cmdlets/Set-PnPTenant.html) ·
[register an Entra app](https://pnp.github.io/powershell/articles/registerapplication.html)*

This setting controls whether external users receive the **Everyone** claim.
It does not grant site access by itself.

Then add *Everyone* to the site's Visitors group. The easiest path is the GUI:
**Site Settings → People and Groups → [Site] Visitors → New → Add Users**
→ search for *Everyone* → **Share**. Alternatively via PowerShell:

PowerShell prerequisites for the commands below:

- **Windows / SharePoint Online Management Shell:** install
  `Microsoft.Online.SharePoint.PowerShell` once.
- Prefer `Install-PSResource` for module installation. On Windows PowerShell
  5.1, first update
  [PowerShellGet / PSResourceGet](https://learn.microsoft.com/powershell/gallery/powershellget/install-powershellget?view=powershellget-3.x)
  because `Install-PSResource` isn't available out of the box.
- **PnP path:** use **PowerShell 7+** even on Windows, install
  [PnP PowerShell](https://pnp.github.io/powershell/) once, and
  [register your own Entra app](https://pnp.github.io/powershell/articles/registerapplication.html)
  because `Connect-PnPOnline -Interactive` requires a client ID.

```powershell
# SharePoint Online Management Shell (Windows):
# Install once: Install-PSResource Microsoft.Online.SharePoint.PowerShell -Repository PSGallery -Scope CurrentUser
# Connect-SPOService must already be active (see Enable step above)
Add-SPOUser -Site "https://<tenant>.sharepoint.com/sites/<landing-site>" `
    -LoginName "c:0(.s|true" -Group "<SiteName> Visitors"

# PnP PowerShell (cross-platform; PowerShell 7+, also on Windows):
# Install once: Install-PSResource PnP.PowerShell -Repository PSGallery -Scope CurrentUser
# Register once: https://pnp.github.io/powershell/articles/registerapplication.html
# Connect to the site, not the admin URL:
Connect-PnPOnline -Url "https://<tenant>.sharepoint.com/sites/<landing-site>" `
    -ClientId "<your-pnp-app-client-id>" -Interactive
Add-PnPGroupMember -LoginName "c:0(.s|true" -Group "<SiteName> Visitors"
```

*Cmdlet references:
[`Add-SPOUser`](https://learn.microsoft.com/powershell/module/sharepoint-online/add-spouser) ·
[`Add-PnPGroupMember`](https://pnp.github.io/powershell/cmdlets/Add-PnPGroupMember.html) ·
[register an Entra app](https://pnp.github.io/powershell/articles/registerapplication.html)*

> **Pitfall — similar-sounding groups:**
>
> - *Everyone* — includes B2B guests ✓
> - *Everyone except external users* — **excludes** guests ✗

#### Alternative: static Entra security group

If your organisation uses an **automated guest invitation workflow** — rather than
implicit invitations triggered by sharing content in Teams or SharePoint — a
dedicated static Entra security group populated at invitation time is a viable
alternative. The group membership is immediately correct in Entra ID, so SharePoint
Online can resolve it on the next access check, typically within seconds to a few
minutes. This contrasts with dynamic Entra groups, where Entra itself must first
re-evaluate the dynamic membership rule — a process that can take up to 24 hours —
before SharePoint can reflect the change.

Use this alternative only when your guest invitation flow already populates a
dedicated access group predictably.

<details>
<summary>Expand static Entra security group guidance</summary>

The *Everyone* group remains the default recommendation because the
`c:0(.s|true` claim is evaluated directly by SharePoint Online's own
authentication layer. A static Entra group still requires SharePoint to
resolve the user's current Entra group memberships before access is granted,
which adds a dependency on that resolution path even when it is usually fast.

</details>

### Step 4 - Ensure external sharing is enabled

SharePoint's tenant-level sharing setting acts as a **ceiling**: individual
sites cannot be more permissive than the tenant allows, but they can be
more restrictive. What matters here is the setting on the landing page site
itself:

- **Active sites → [landing page site] → Policies → External sharing** —
  set to at least *Existing guests only*.

If that option is greyed out or missing, the tenant-level ceiling is too
restrictive. Raise it under **SharePoint Admin Center → Policies → Sharing**
to at least *Existing guests only*, then configure the site.

For background on how SharePoint sharing levels interact, see
[External sharing overview](https://learn.microsoft.com/sharepoint/external-sharing-overview)
in the Microsoft documentation.

---

## Guest Sponsor API

> The [Setup diagram](architecture-diagram.md#setup--admin-roles-and-automation-recommended-path)
> gives a visual overview of all admin roles and deployment steps involved.

This section is ordered by execution sequence. Items marked **Alternative** or
**Optional** are only needed when your environment or operating model requires them.

### Step 1 - Confirm prerequisites and required roles

**Required tooling:**

- [PowerShell 7+](https://learn.microsoft.com/powershell/scripting/install/installing-powershell)
  when using the PowerShell command directly.
- On macOS or Linux, the `install.sh` bootstrapper can install PowerShell
  first and then hand off to the same PowerShell installer.

**Required roles:**

| Scope | Required role |
|---|---|
| Subscription (only when this run still needs provider registration or resource-group creation) | **Owner** for a single-role path, or **Contributor** + an access-management role (**User Access Administrator** or **Role Based Access Control Administrator**) for a split least-privilege path |
| Resource group (normal steady-state path, including first deployment into a pre-created resource group after the providers are already registered) | **Owner** for a single-role path, or **Contributor** + an access-management role (**User Access Administrator** or **Role Based Access Control Administrator**) |
| Entra ID | **Cloud Application Administrator** — to create and configure the App Registration |
| Entra ID | **Privileged Role Administrator** — to assign Graph app roles to the Managed Identity |

> The important distinction is not "first deployment" versus "update", but
> whether this run still includes **subscription-scoped bootstrap actions**.
> If the deployment still needs to register providers or create the resource
> group, use Azure rights inherited from the **subscription**: either
> subscription-scoped **Owner** alone, or subscription-scoped
> **Contributor** + an access-management role (**User Access Administrator**
> or **Role Based Access Control Administrator**). Contributor covers
> provider registration and optional resource-group creation, while the
> access-management role covers the storage-account role assignments.
>
> Once the providers are registered and the resource group already exists,
> the normal path is resource-group-scoped **Owner** alone or
> resource-group-scoped **Contributor** + an access-management role
> (**User Access Administrator** or **Role Based Access Control
> Administrator**).
> That narrower scope is sufficient both for routine updates and for a
> first rollout into a pre-created resource group.
> **Contributor** alone isn't sufficient because the template always deploys
> `Microsoft.Authorization/roleAssignments` for the Function App's Managed
> Identity on the Storage Account, and ARM incremental deployments re-evaluate
> resources that remain in the template. If a later update first enables a
> previously unregistered provider, that run again needs subscription-scoped
> **Contributor** (or **Owner**) for the provider registration step.
>
> **Global Administrator** replaces both Entra requirements with a single role.
> The Azure roles still need to be granted separately and cannot be substituted
> by any Entra directory role.

If your organisation uses
[PIM](https://learn.microsoft.com/entra/id-governance/privileged-identity-management/pim-configure),
activate the Entra roles before running the script. The deployment wizard
checks the visible Azure and Entra permissions up front and warns when roles
are missing.

### Step 2 - Run the deployment wizard

The `install.ps1` script is the recommended entry point. It resolves the infra
bundle in this order: explicit `-Version`, stamped release metadata in tagged
installers, then the newest published release. `main` is used only when you
request it explicitly. The script then runs the interactive deployment wizard
(`deploy-azure.ps1`) and cleans up afterwards. No local repository clone is
required.

For the browser-based path, open [Azure Cloud Shell](https://shell.azure.com/).
If you want a quick preview of the current first-run screens, see
[Get started with Azure Cloud Shell](https://learn.microsoft.com/en-us/azure/cloud-shell/get-started/ephemeral).

Run this command in PowerShell 7+:

```powershell
& ([scriptblock]::Create((iwr 'https://raw.githubusercontent.com/workoho/spfx-guest-sponsor-info/main/azure-function/infra/install.ps1').Content))
```

In [Azure Cloud Shell](https://shell.azure.com/), prefer this PowerShell entry point instead of
`install.sh`. For the Azure side of the deployment, this is the recommended
installation path. If `azd` is missing, the wizard can install it into the
Cloud Shell user profile without sudo. With persisted Cloud Shell storage,
that is usually a one-time setup; ephemeral sessions may need the `azd`
install again.

The wizard does not reuse the ambient Cloud Shell login and asks for a device
code sign-in instead. Cloud Shell authenticates through its own application,
whose Microsoft Graph scopes do not cover creating the EasyAuth app
registration — no directory role can compensate for that. The run keeps its
own `AZURE_CONFIG_DIR` and `AZD_CONFIG_DIR`, so the ambient Cloud Shell
session stays untouched.

Plan for two constraints before starting:

- **Device code sign-in must be permitted.** Conditional Access can block the
  device code flow tenant-wide. Where it is blocked, run the installer outside
  Cloud Shell — a local console uses browser sign-in — or have the policy
  adjusted for the deploying account.
- **PAW-restricted accounts must confirm on the PAW.** If the deploying admin
  account may only sign in from a Privileged Access Workstation, open the
  device code URL on that workstation. Confirming from any other device fails
  at sign-in, no matter where Cloud Shell itself is open.

On macOS or Linux, you can start from a plain shell instead. The shell
bootstrapper installs PowerShell when needed, downloads `install.ps1`, and then
hands off to the same deployment wizard:

```bash
curl -fsSL https://raw.githubusercontent.com/workoho/spfx-guest-sponsor-info/main/azure-function/infra/install.sh | bash
```

To pass PowerShell installer parameters through the shell bootstrapper, use
`bash -s --`:

```bash
curl -fsSL https://raw.githubusercontent.com/workoho/spfx-guest-sponsor-info/main/azure-function/infra/install.sh | bash -s -- -Version v1.2.0
```

`-Version` selects the installer/infra payload and supports only `latest`,
`main`, or a release tag such as `v1.2.0`. When `-AppVersion` is omitted,
release-based `-Version` values also pin the Azure Function package to the
same release. Treat `-AppVersion` as an expert override, or use it together
with `-Version main`.

If your Azure account is a guest in other tenants and `az login` reports
Conditional Access warnings for those tenants, pass the target Azure/Entra
tenant ID explicitly:

```powershell
& ([scriptblock]::Create((iwr 'https://raw.githubusercontent.com/workoho/spfx-guest-sponsor-info/main/azure-function/infra/install.ps1').Content)) -AzureTenantId <tenant-id>
```

```bash
curl -fsSL https://raw.githubusercontent.com/workoho/spfx-guest-sponsor-info/main/azure-function/infra/install.sh | bash -s -- -AzureTenantId <tenant-id>
```

The selected Azure subscription must belong to the same Entra tenant as the
SharePoint tenant where the web part is installed. The wizard validates the
selected Azure tenant against the SharePoint tenant name and requires explicit
confirmation if they do not appear to match, for example after a SharePoint
domain rename.

Azure CLI login mode defaults to `auto`: browser login for local consoles,
reusing the existing session in Azure Cloud Shell, and device code for other
remote or headless terminals. Use `-AzureLoginMode browser` when device code
is disabled for the affected account or when Cloud Shell needs a fresh browser
sign-in, or `-AzureLoginMode device-code` when browser launch is unavailable.

```powershell
& ([scriptblock]::Create((iwr 'https://raw.githubusercontent.com/workoho/spfx-guest-sponsor-info/main/azure-function/infra/install.ps1').Content)) -AzureLoginMode browser
```

```bash
curl -fsSL https://raw.githubusercontent.com/workoho/spfx-guest-sponsor-info/main/azure-function/infra/install.sh | bash -s -- -AzureLoginMode device-code
```

To check local tools, sign-in, subscription selection, and visible Azure/Entra
roles without deploying resources, add `-PreflightOnly`:

```powershell
& ([scriptblock]::Create((iwr 'https://raw.githubusercontent.com/workoho/spfx-guest-sponsor-info/main/azure-function/infra/install.ps1').Content)) -PreflightOnly
```

```bash
curl -fsSL https://raw.githubusercontent.com/workoho/spfx-guest-sponsor-info/main/azure-function/infra/install.sh | bash -s -- -PreflightOnly
```

For a full parameter walkthrough and real `azd provision --preview` without
creating Azure resources, use PowerShell `-WhatIf`:

```powershell
& ([scriptblock]::Create((iwr 'https://raw.githubusercontent.com/workoho/spfx-guest-sponsor-info/main/azure-function/infra/install.ps1').Content)) -WhatIf
```

[Azure Developer CLI (azd)](https://aka.ms/azd) is installed automatically if
not already present. The wizard walks through selecting a subscription and
resource group, then runs the deployment in three stages: it prepares the
EasyAuth App Registration first, runs the Azure-only `azd provision` phase,
and finally assigns Microsoft Graph permissions plus a Function App restart.

---

### Step 2 (Alternative) - Run from a local infra ZIP

Use this path instead of Step 2 when you need to inspect or customise the
deployment files before running them. Download the
`guest-sponsor-info-infra.zip` from
[GitHub Releases](https://github.com/workoho/spfx-guest-sponsor-info/releases),
extract it to a local directory, and run `deploy-azure.ps1` directly:

<details>
<summary>Expand local infra ZIP instructions</summary>

```powershell
# Extract the ZIP (example):
Expand-Archive -Path guest-sponsor-info-infra.zip -DestinationPath ./infra

# Run the wizard from the extracted directory:
Set-Location ./infra
./deploy-azure.ps1
```

The wizard behaviour is identical to the `install.ps1` path — the ZIP simply
provides the files locally so you can review them first.

Advanced operator path: from the extracted ZIP (or a local repository clone),
you can also run `azd provision --no-prompt` directly after selecting the azd
environment. The hooks derive `AZURE_TENANT_ID`, `AZURE_FUNCTION_APP_NAME`,
and `AZURE_WEB_PART_CLIENT_ID` when they are missing, and direct azd
runs also complete the post-Azure Graph-permission and restart phase unless
`AZURE_SKIP_GRAPH_ROLE_ASSIGNMENTS=true` is set.

</details>

---

### Step 3 (Optional) - Configure Flex Consumption parameters

The Azure Function uses the **Flex Consumption** plan. If the defaults are acceptable, skip
this step.

<details>
<summary>Expand optional Flex Consumption parameters</summary>

| Parameter | Description |
|---|---|
| `alwaysReadyInstances` | Pre-warmed instances. `1` eliminates cold starts (~€2-5/month). Default: `0`. |
| `maximumFlexInstances` | Hard upper bound on scale-out (cost ceiling). 1-1000. Default: `10`. |
| `instanceMemoryMB` | `512` or `2048`. Default: `512`. |

Flex Consumption is not available in every Azure region. Check
[aka.ms/flex-region](https://aka.ms/flex-region) before choosing a deployment location.

</details>

> [!WARNING]
> The deployment runs as an azd **deployment stack** that deletes resources the
> template no longer declares. Turning off an optional part on a later run, for
> example `deployAzureMaps=false` or `enableMonitoring=false`, deletes its
> resources on that run, including the Log Analytics data of the monitoring
> stack.

### Step 4 - Record the deployment outputs

At the end of the run, `deploy-azure.ps1` prints:

| Value | Used for |
|---|---|
| **Guest Sponsor API Base URL** (`functionAppUrl`) | Web part property pane → **Guest Sponsor API Base URL** |
| **Web Part Client ID** (`webPartClientId`) | Web part property pane → **Guest Sponsor API Client ID** |

You can also retrieve them later:

```powershell
azd env get-values
```

### Step 5 - Configure the web part

With Phase 1 and Phase 2 complete, finish the connection on the landing page
itself:

1. Open the landing page in edit mode and add **Guest Sponsor Info** if the app
  was installed on the site but the web part is not yet on the page.
2. Open the web part property pane. If the built-in Setup Wizard opens
  automatically, use that instead of entering the same values manually.
3. Paste the values from Step 4 into **Guest Sponsor API Base URL** and
  **Guest Sponsor API Client ID**.
4. Save or publish the page.
5. Verify the connection. If the page is opened by a real guest, the web part
  should load sponsor data from the API. If you are still configuring the page
  as an admin, use the web part's diagnostics and setup UI to confirm that
  token acquisition and API calls reach the expected tenant resources.

---

### Advanced scenario - Deploy from a Privileged Access Workstation (PAW)

On PAW environments where **Privileged Role Administrator** cannot be
activated (required to assign Graph app roles to Managed Identities), the
standard `deploy-azure.ps1` path prepares the App Registration, so you only
need to defer the Graph role assignments.

Use this advanced path only when Graph app-role assignment must happen from a
separate privileged workstation.

<details>
<summary>Expand PAW deployment steps</summary>

> **Note:** The App Registration is always created by the separate Entra
> bootstrap (`entra-auth.bicep`) before the Azure-only `azd provision` phase.
> The Graph app role assignment step runs via `assign-graph-permissions.bicep`
> after the Azure-only `azd provision` phase, so only that Privileged Role
> Administrator step can be deferred. Cloud Application Administrator is
> always required for the Entra bootstrap to succeed.

[Azure Cloud Shell](https://shell.azure.com/) is often the simplest Step A environment on a PAW. It runs
in the browser, uses Cloud Shell's own PowerShell / Azure CLI toolchain, and
does not depend on what is installed locally on the PAW. If your PAW policy
allows access to [Azure Cloud Shell](https://shell.azure.com/), prefer that
path for the deployment step.

**Prerequisites (Azure Cloud Shell or standard machine):**

- PowerShell 7+
- Azure Owner on the subscription for a single-role bootstrap run, or Azure
  Contributor + an access-management role (User Access Administrator or Role
  Based Access Control Administrator) on the subscription when this run still
  needs provider registration or resource-group creation. Otherwise, the
  normal path is resource-group-scoped Owner alone or resource-group-scoped
  Contributor plus an access-management role once the providers are
  registered and the resource group exists.
- Entra **Cloud Application Administrator** (for the Entra bootstrap to create the App Registration)

#### Step A — Run the deployment with role assignments deferred

```powershell
& ([scriptblock]::Create((iwr 'https://raw.githubusercontent.com/workoho/spfx-guest-sponsor-info/main/azure-function/infra/install.ps1').Content)) -SkipGraphRoleAssignments $true
```

The wizard summary lists the deferred Graph role assignments, prints the
Managed Identity Object ID, and includes the command to run in Step B.

This split is also the trust boundary: Step A lets the deployment
automation create or update the Entra App Registration through the dedicated
Entra bootstrap. Step B
keeps the Privileged Role Administrator action separate, so each admin can
decide whether to use `setup-graph-permissions.ps1` on the PAW or the lower-
level Graph Explorer fallback below.

**Required Azure roles:** Use subscription-scoped Owner if this run still has
to register providers or create the resource group and one Azure role should
cover everything, or use subscription-scoped Contributor plus an access-
management role (User Access Administrator or Role Based Access Control
Administrator) as the split least-privilege pair. Once those bootstrap
actions are already done, the normal path is resource-group-scoped Owner
alone or resource-group-scoped Contributor plus an access-management role.
**Required Entra roles:** Cloud Application Administrator (Entra bootstrap creates App Registration)

#### Step B — On the PAW: assign Graph permissions

Copy `setup-graph-permissions.ps1` from the extracted infra ZIP you deployed
with, or download it from the same release on
[GitHub Releases](https://github.com/workoho/spfx-guest-sponsor-info/releases)
(`releases/download/v<version>/setup-graph-permissions.ps1`, not the
`releases/latest` redirect). The deployment summary in Step A prints the
path or URL of the script that matches the deployed release; after
`install.ps1 -Version main` it is the current `main` branch instead. Transfer
it to the PAW and run it with the values from Step A:

```powershell
./setup-graph-permissions.ps1 `
    -ManagedIdentityObjectId <object-id-from-step-a> `
    -TenantId <your-tenant-id>
```

This script assigns Microsoft Graph application permissions to the Managed
Identity: `User.Read.All`, `Presence.Read.All` (optional),
`MailboxSettings.Read` (optional), `TeamMember.Read.All` (optional).

If the PAW cannot run `setup-graph-permissions.ps1` (for example because local
script execution is blocked), you can perform the same assignment manually with
only the `Microsoft.Graph.Authentication` module. This fallback does not need
any `Az.*` modules as long as you already have the `managedIdentityObjectId`
from Step A:

For module installation, prefer `Install-PSResource`. On Windows PowerShell
5.1, first update
[PowerShellGet / PSResourceGet](https://learn.microsoft.com/powershell/gallery/powershellget/install-powershellget?view=powershellget-3.x)
because `Install-PSResource` isn't available out of the box.

> **PAW policy note:** This fallback still depends on a working
> `Microsoft.Graph.Authentication` module on the PAW. The published module is
> not a single self-contained script; it loads PowerShell files plus multiple
> DLL dependencies (including native `msalruntime*.dll` files). AppLocker can
> explicitly control scripts and DLLs, and App Control for Business (formerly
> WDAC) can also force PowerShell into restricted language modes for untrusted
> modules. In other words: even without any `.exe` files, a hardened PAW can
> still block module installation, import, or runtime loading. If that happens,
> the practical fallback is to ask the PAW / Tier-0 administrators to provide
> an approved, working `Microsoft.Graph.Authentication` module on that device.
> How they package or pre-stage it is outside the scope of this guide.

```powershell
if (-not (Get-Module -ListAvailable Microsoft.Graph.Authentication)) {
  Install-PSResource Microsoft.Graph.Authentication -Repository PSGallery -Scope CurrentUser
}
Import-Module Microsoft.Graph.Authentication

$tenantId = '<your-tenant-id>'
$managedIdentityObjectId = '<object-id-from-step-a>'
$permissions = @(
  'User.Read.All'
  'Presence.Read.All'      # optional
  'MailboxSettings.Read'   # optional
  'TeamMember.Read.All'    # optional
)

Connect-MgGraph -TenantId $tenantId -Scopes 'Application.Read.All', 'AppRoleAssignment.ReadWrite.All'

$graphSp = (Invoke-MgGraphRequest -Method GET `
  -Uri "https://graph.microsoft.com/v1.0/servicePrincipals?`$filter=appId eq '00000003-0000-0000-c000-000000000000'&`$select=id,appRoles" `
  -OutputType PSObject).value[0]

$existingAssignments = Invoke-MgGraphRequest -Method GET `
  -Uri "https://graph.microsoft.com/v1.0/servicePrincipals/$managedIdentityObjectId/appRoleAssignments?`$select=appRoleId" `
  -OutputType PSObject

$existingRoleIds = @{}
foreach ($assignment in $existingAssignments.value) {
  $existingRoleIds[$assignment.appRoleId] = $true
}

foreach ($permission in $permissions) {
  $appRole = $graphSp.appRoles | Where-Object {
    $_.value -eq $permission -and $_.allowedMemberTypes -contains 'Application'
  }

  if (-not $appRole) {
    Write-Warning "$permission is not available in this tenant. Skipping."
    continue
  }

  if ($existingRoleIds.ContainsKey($appRole.id)) {
    Write-Host "$permission already assigned."
    continue
  }

  Invoke-MgGraphRequest -Method POST `
    -Uri "https://graph.microsoft.com/v1.0/servicePrincipals/$managedIdentityObjectId/appRoleAssignments" `
    -Body @{
      principalId = $managedIdentityObjectId
      resourceId  = $graphSp.id
      appRoleId   = $appRole.id
    }
}
```

If the PAW cannot install or load any PowerShell modules at all, you can do the
same assignment in [Graph Explorer](https://developer.microsoft.com/graph/graph-explorer).
This uses the same Microsoft Graph API, but sends the requests manually from
the browser:

1. Sign in to Graph Explorer as a user with **Privileged Role Administrator**.
2. Consent to the delegated permissions **Application.Read.All** and
   **AppRoleAssignment.ReadWrite.All** for Graph Explorer.
3. Retrieve the Microsoft Graph service principal and its app roles:

   ```http
   GET https://graph.microsoft.com/v1.0/servicePrincipals?$filter=displayName eq 'Microsoft Graph'&$select=id,appRoles
   ```

   Record the Graph service principal `id` and the `appRoles[].id` values for
   the permissions you want to grant (`User.Read.All`, optionally
   `Presence.Read.All`, `MailboxSettings.Read`, `TeamMember.Read.All`).

4. Retrieve existing assignments on the Managed Identity so you do not create
   duplicates:

   ```http
   GET https://graph.microsoft.com/v1.0/servicePrincipals/<managed-identity-object-id>/appRoleAssignments?$select=appRoleId
   ```

5. For each missing permission, create the assignment:

   ```http
   POST https://graph.microsoft.com/v1.0/servicePrincipals/<managed-identity-object-id>/appRoleAssignments
   Content-Type: application/json

   {
     "principalId": "<managed-identity-object-id>",
     "resourceId": "<microsoft-graph-service-principal-id>",
     "appRoleId": "<permission-app-role-id>"
   }
   ```

6. Repeat the POST only for the permissions you actually need.

This Graph Explorer path is intentionally low-level. Changes take effect
immediately and are not wrapped in any helper logic, so double-check the three
IDs before sending the request.

Use the Azure portal only for lookup and verification here:

1. **Azure Portal -> Function App -> Identity** to copy the Managed Identity
   Object ID.
2. **Microsoft Entra admin center -> Enterprise applications -> Microsoft
   Graph** if you need to inspect the Graph service principal itself.
3. **Microsoft Entra admin center -> Enterprise applications -> [managed
   identity service principal] -> Permissions** to review the resulting grants.

This guide does not document a portal-only grant path for managed identities.
Microsoft's documented assignment path for this scenario is Microsoft Graph
PowerShell or Microsoft Graph API, and the portal is best treated as the place
to find object IDs and confirm the result afterwards.

**Required Entra roles on the PAW account:**
`Privileged Role Administrator` (to assign Graph app roles)

> **Do not use enterprise application ownership as a shortcut here.** Future
> Microsoft Graph app-role changes still require `Privileged Role Administrator`
> (or a higher Entra role), because the assignment operation itself remains a
> high-privilege tenant action. In this guide, keep Graph permission changes in
> the PAW / privileged-admin workflow and prefer PIM-activated roles over
> permanent ownership grants on the managed identity's service principal.

</details>

### Moving to the user-assigned managed identity

The Function App runs as a user-assigned managed identity named
`<function-app-name>-id`. Installations deployed with an earlier release ran
as the Function App's system-assigned identity. This section moves such an
installation over without an outage. A new installation needs none of it.

**Does this apply to you?** In the Azure portal, open the Function App →
**Settings** → **Identity**. If **System assigned** shows **Status: On** and
the **User assigned** tab is empty, or lists `<function-app-name>-id` while you
have not finished step 3 below, it does.

**Why three steps.** Two delays decide the order. Azure role assignments can
take up to 10 minutes to take effect. Microsoft Graph app roles travel inside
the access token, and Azure caches a managed identity's tokens for about 24
hours, so an identity that asks for a Graph token before it holds its app
roles keeps getting a token without them. The user-assigned identity therefore
receives every role first and is used only afterwards, and the system-assigned
identity keeps its roles until the switch has proven itself.

| Step | Value of `-SystemAssignedIdentity` | The app runs as | System-assigned identity |
|---|---|---|---|
| 1 | `active` | system-assigned identity | attached, keeps its roles |
| 2 | `standby` | user-assigned identity | attached, keeps its roles (rollback) |
| 3 | `removed` | user-assigned identity | removed, its role assignments deleted |

Each step is one run of the deployment wizard from
[Step 2](#step-2---run-the-deployment-wizard) with the parameter added to the
`install.ps1` command, for example:

```powershell
& ([scriptblock]::Create((iwr 'https://raw.githubusercontent.com/workoho/spfx-guest-sponsor-info/main/azure-function/infra/install.ps1').Content)) -SystemAssignedIdentity standby
```

Without the parameter the deployment keeps the step the app is in now, so a
routine update never switches the identity. If you run `azd provision`
directly, set the step in the azd environment instead:
`azd env set AZURE_FUNCTION_SYSTEM_IDENTITY standby`.

#### Step 1 — Add the user-assigned identity (`active`)

Run the deployment wizard of the new release. Passing `-SystemAssignedIdentity active`
is optional here: the deployment picks it for an app that still runs as its
system-assigned identity, and the wizard says so.

This run creates `<function-app-name>-id` and gives it the same Azure roles
the app has: Storage Blob Data Owner and Storage Table Data Contributor on the
storage account, Monitoring Metrics Publisher on Application Insights, and
Azure Maps Search and Render Data Reader on the Azure Maps account. The app
keeps running as its system-assigned identity.

The Microsoft Graph app roles go to the new identity as well:

- With **Privileged Role Administrator** active, the wizard assigns them at
  the end of the run.
- With `-SkipGraphRoleAssignments $true`, run `setup-graph-permissions.ps1`
  with the `managedIdentityObjectId` the wizard prints, as in
  [Step B of the PAW scenario](#step-b--on-the-paw-assign-graph-permissions).
  This is the object ID of `<function-app-name>-id`, not of the Function App.

Before step 2, check that `<function-app-name>-id` holds the Graph app roles:
Microsoft Entra admin center → **Enterprise applications** → filter
**Application type: Managed Identities** → `<function-app-name>-id` →
**Permissions**. `User.Read.All` must be listed; the three optional roles
should be listed where your tenant offers them. Then wait at least 10 minutes
after the run, so the Azure role assignments are in effect.

#### Step 2 — Switch the app (`standby`)

Run the wizard with `-SystemAssignedIdentity standby`. The app now runs as
`<function-app-name>-id`: the deployment sets `AZURE_CLIENT_ID`,
`AzureWebJobsStorage__clientId` and the client ID in
`APPLICATIONINSIGHTS_AUTHENTICATION_STRING`, and points the deployment storage
at the identity. Changing the app settings restarts the app.

The deployment refuses `standby` for an app that has no user-assigned
identity yet, and `removed` for an app that still runs as its system-assigned
identity, so neither step 1 nor step 2 can be skipped by mistake. It also
refuses `active` for a new installation and after step 3, where a new
system-assigned identity would have no Graph app roles.

Check the installation: open the landing page as a guest or with the web
part's diagnostics, and look for new failures in Application Insights. If
anything fails, run the wizard with `-SystemAssignedIdentity active`. The app
then runs as its system-assigned identity again, which still holds all its
roles.

#### Step 3 — Remove the system-assigned identity (`removed`)

Once the installation has worked for a while in step 2, run the wizard with
`-SystemAssignedIdentity removed`. This run takes the system-assigned identity
off the Function App, which deletes it from Microsoft Entra ID together with
its Microsoft Graph app role assignments. Its Azure role assignments leave the
template, and the deployment stack deletes them.

This step cannot be undone: switching the system-assigned identity on again
creates a new identity without any roles.

Afterwards, check **Access control (IAM)** → **Role assignments** on the
resource group. Azure does not delete role assignments of a deleted identity
by itself; the deployment stack does here. Should an assignment shown as
**Identity not found** remain, remove it.

#### Sources

Checked against Microsoft Learn on 2026-12-11:

- [App settings reference for Azure Functions](https://learn.microsoft.com/azure/azure-functions/functions-app-settings#azurewebjobsstorage__clientid):
  `AzureWebJobsStorage__clientId` and the user-assigned form of
  `APPLICATIONINSIGHTS_AUTHENTICATION_STRING`; without a client ID the host
  uses the system-assigned identity.
- [Use managed identities for App Service and Azure Functions](https://learn.microsoft.com/azure/app-service/overview-managed-identity):
  an app can have both identity types at once; removing the system-assigned
  identity deletes it from Microsoft Entra ID; the token cache of about
  24 hours.
- [Managed identity best practice recommendations](https://learn.microsoft.com/entra/identity/managed-identities-azure-resources/managed-identity-best-practice-recommendations):
  role and app-role changes only arrive with a new token; role assignments
  of a deleted identity stay as **Identity not found**.
- [Troubleshoot Azure RBAC](https://learn.microsoft.com/azure/role-based-access-control/troubleshooting#azure-role-assignments):
  up to 10 minutes until a role assignment takes effect.
- [Create and manage function apps in the Flex Consumption plan](https://learn.microsoft.com/azure/azure-functions/flex-consumption-how-to#configure-deployment-settings):
  deployment storage authenticated with a user-assigned identity.
- [Create and deploy Azure deployment stacks in Bicep](https://learn.microsoft.com/azure/azure-resource-manager/bicep/deployment-stacks#update-deployment-stacks):
  with `actionOnUnmanage` set to delete, an update deletes the resources the
  template no longer declares.
- [ManagedIdentityCredential class](https://learn.microsoft.com/javascript/api/@azure/identity/managedidentitycredential):
  the client ID of a user-assigned identity is passed to the constructor.

---

## Administration and Operations

Deployment and day-2 operations are split into separate guides:

- [operations.md](operations.md) for ongoing administration, including:
  web part updates, inline map configuration, and function update playbooks.
- [security-assessment.md](security-assessment.md) for security posture,
  threat boundaries, and deployment trust assumptions.
- [telemetry.md](telemetry.md) for Customer Usage Attribution, opt-out,
  and verification steps.
