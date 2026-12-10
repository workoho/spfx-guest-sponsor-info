---
layout: doc
lang: en
title: Install
permalink: /en/install/
description: >-
  Install Guest Sponsor Info in your Microsoft 365 tenant: download the
  package from GitHub, add it to SharePoint, deploy the Guest Sponsor API to
  Azure, and connect the web part on your landing page.
lead: >-
  One way to install, in numbered steps, for SharePoint administrators who
  are not developers. Three parts, about an hour in total.
---

This page leaves out the alternatives and the reasons behind each step.
Both are in the [Setup Reference]({{ '/en/setup/' | relative_url }}).

## Before you start

You need:

- the **SharePoint Administrator** role in Microsoft 365, for Part 1;
- an Azure subscription in the same tenant, where you are **Owner**, and
  the Entra roles **Cloud Application Administrator** and **Privileged Role
  Administrator**, for Part 2. A Global Administrator holds both Entra
  roles;
- a Windows computer with
  [PowerShell 7](https://learn.microsoft.com/powershell/scripting/install/installing-powershell-on-windows),
  for the one command in Part 1;
- a SharePoint communication site that will be your guest landing page.

Guest Sponsor Info is free to use. You install it from its GitHub release;
it is not listed in the Microsoft marketplace.

## Part 1: Install the web part in SharePoint

### Step 1: Download the package

Open the
[latest release on GitHub](https://github.com/workoho/spfx-guest-sponsor-info/releases/latest)
and download `guest-sponsor-info.sppkg` from the **Assets** list at the
bottom of the page.

### Step 2: Upload it to your app catalog

1. In the
   [SharePoint admin center](https://go.microsoft.com/fwlink/?linkid=2185077),
   go to **More features** and select **Open** under **Apps**.
   The **Manage apps** page opens.
2. Select **Upload** and choose `guest-sponsor-info.sppkg`.
3. The **Enable app** panel opens. Select **Enable app**, then **Close**.

**Guest Sponsor Info for Microsoft Entra B2B** is now listed on the Manage
apps page. SharePoint shows no permission request for it: the web part asks
for no Microsoft Graph permissions of its own.

### Step 3: Let guests load the web part

Guests have no access to your app catalog, so they cannot load the web part
from there. The Office 365 Public CDN serves the web part's script files to
them instead. Turning it on takes one command, once per tenant.

Open PowerShell 7 and run these lines. Replace `contoso` with your tenant
name. `Connect-SPOService` opens a browser window for you to sign in.

```powershell
Install-PSResource Microsoft.Online.SharePoint.PowerShell -Scope CurrentUser
Connect-SPOService -Url "https://contoso-admin.sharepoint.com"
Set-SPOTenantCdnEnabled -CdnType Public -Enable $true
```

When PowerShell asks you to confirm, answer `Y`. The CDN takes up to 15
minutes to become active. Nothing else changes: the web part picks it up by
itself.

The Public CDN only serves files from folders you approve. By default those
are the folder SharePoint uses for web part scripts, the Style Library and
the master page gallery, never document libraries with your content.

### Step 4: Give guests access to the landing page site

Guests need to be able to read the landing page site.

1. In the SharePoint admin center, go to **Sites → Active sites**, select
   your landing page site, open the **Settings** tab and set
   **External file sharing** to at least **Existing guests**.
2. On the landing page site, share it with your guests. The fastest way is
   to share it with the **Everyone** group: **Settings → Site permissions →
   Share site**, enter *Everyone*, choose **Read** and select **Add**.

Pick **Everyone**, not *Everyone except external users*: the second one
leaves guests out.

If *Everyone* does not show up in the search, your tenant hides it from
guests. Running `Set-SPOTenant -ShowEveryoneClaim $true` in the PowerShell
window from Step 3 makes it available. That also gives guests access to
every other site that is shared with *Everyone*, so check that list first or
use a security group with your guests instead.

### Step 5: Add the app to the landing page site

1. On the landing page site, open **Settings → Site contents**.
2. Select **New → App**.
3. Under **From your organization**, select **Guest Sponsor Info for
   Microsoft Entra B2B** and then **Add**.

The app appears in **Site contents**, and the web part is available in the
page editor of this site.

## Part 2: Deploy the Guest Sponsor API

The web part needs a small Azure Function, the Guest Sponsor API, to read
sponsor data from Microsoft Graph on the guest's behalf. An installer sets
it up in your Azure subscription.

1. Open [Azure Cloud Shell](https://shell.azure.com/) and choose
   **PowerShell**.
2. Paste this command and press Enter:

   ```powershell
   & ([scriptblock]::Create((iwr 'https://raw.githubusercontent.com/workoho/spfx-guest-sponsor-info/main/azure-function/infra/install.ps1').Content))
   ```

3. The installer shows a code and a sign-in address. Open the address,
   enter the code and sign in with your admin account.
4. Answer the questions: subscription, resource group, Azure region and your
   SharePoint tenant name. Leave the Function App name empty, and keep the
   defaults for everything else.

At the end the installer prints two values. Copy both:

- **Guest Sponsor API Base URL**, for example
  `https://guest-sponsor-info-xyz.azurewebsites.net`
- **Web Part Client ID**, a GUID

If your organization blocks the code sign-in in item 3 above, run the same command
in PowerShell 7 on your own computer instead. It then signs you in through
your browser.

## Part 3: Add the web part to the landing page

1. Open the landing page, select **Edit**, and add the **Guest Sponsor
   Info** web part near the top of the page.
2. The **Setup Wizard** opens. Choose **Guest Sponsor API** and paste the
   two values from Part 2.
3. Publish the page.

In edit mode you see sample sponsor cards, so you can check the layout
right away. Guests see their own sponsors.

To confirm that guests can load everything, open the web part settings
(the gear icon in edit mode) and look at the **Guest Accessibility**
section. It checks the CDN, the site permissions and external sharing, and
says what to fix if a check fails.

<figure class="doc-screenshot">
  <img src="{{ '/assets/images/my-sponsors-setup-wizard.jpg' | relative_url }}"
    alt="Setup Wizard step showing the choice between Guest Sponsor API and Demo Mode."
    class="doc-screenshot__img" data-zoomable>
  <figcaption class="doc-screenshot__caption">
    The Setup Wizard opens the first time you add the web part to a page.
  </figcaption>
</figure>

## Updating to a new version

Download the new `guest-sponsor-info.sppkg` from the
[releases page](https://github.com/workoho/spfx-guest-sponsor-info/releases)
and upload it on the **Manage apps** page again, replacing the old file.
If **Site contents** on the landing page site then shows an update for the
app, apply it. The web part settings show a link when a new release is
out.

## More detail

This page shows one way to install. The
[Setup Reference]({{ '/en/setup/' | relative_url }}) explains the choices behind
each step and the alternatives, such as a site collection app catalog
instead of the Public CDN, deploying from a Privileged Access Workstation,
or the exact Azure roles for a least-privilege rollout.

If you get stuck, see [Support]({{ '/en/support/' | relative_url }}).
