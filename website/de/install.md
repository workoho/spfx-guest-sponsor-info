---
layout: doc
lang: de
title: Installation
permalink: /de/install/
description: >-
  Guest Sponsor Info in Ihrem Microsoft-365-Tenant installieren: Paket von
  GitHub laden, in SharePoint hinzufügen, die Guest Sponsor API in Azure
  bereitstellen und das Web Part auf der Landingpage verbinden.
lead: >-
  Ein Installationsweg in nummerierten Schritten, für alle, die SharePoint
  verwalten, aber nicht entwickeln. Drei Teile, zusammen etwa eine Stunde.
---

Alternativen und die Gründe hinter den einzelnen Schritten stehen nicht
hier, sondern in der [Setup-Referenz]({{ '/de/setup/' | relative_url }}).

## Bevor Sie anfangen

Sie brauchen:

- die Rolle **SharePoint-Administrator** in Microsoft 365, für Teil 1;
- ein Azure-Abonnement im selben Tenant, in dem Sie **Besitzer** sind, und
  die Entra-Rollen **Cloudanwendungsadministrator** und
  **Administrator für privilegierte Rollen**, für Teil 2. Die Rolle
  **Globaler Administrator** umfasst beide Entra-Rollen;
- einen Windows-Rechner mit
  [PowerShell 7](https://learn.microsoft.com/powershell/scripting/install/installing-powershell-on-windows),
  für den einen Befehl in Teil 1;
- eine SharePoint-Kommunikationswebsite, die Ihre Gast-Landingpage wird.

Guest Sponsor Info ist kostenlos. Sie installieren es aus dem
GitHub-Release; im Microsoft Marketplace ist es nicht gelistet.

## Teil 1: Web Part in SharePoint installieren

### Schritt 1: Paket herunterladen

Öffnen Sie das
[aktuelle Release auf GitHub](https://github.com/workoho/spfx-guest-sponsor-info/releases/latest)
und laden Sie `guest-sponsor-info.sppkg` aus der Liste **Assets** unten auf
der Seite herunter.

### Schritt 2: In den App-Katalog hochladen

1. Gehen Sie im
   [SharePoint Admin Center](https://go.microsoft.com/fwlink/?linkid=2185077)
   zu **Weitere Features** und wählen Sie unter **Apps** die Option
   **Öffnen**. Die Seite **Apps verwalten** öffnet sich.
2. Wählen Sie **Hochladen** und dann `guest-sponsor-info.sppkg`.
3. Der Bereich **App aktivieren** öffnet sich. Wählen Sie
   **App aktivieren** und danach **Schließen**.

**Guest Sponsor Info for Microsoft Entra B2B** steht jetzt auf der Seite
Apps verwalten. SharePoint zeigt dafür keine Berechtigungsanfrage: Das Web
Part fordert selbst keine Microsoft-Graph-Berechtigungen an.

### Schritt 3: Gästen das Laden des Web Parts ermöglichen

Gäste haben keinen Zugriff auf Ihren App-Katalog und können das Web Part
von dort nicht laden. Das Office 365 Public CDN liefert ihnen stattdessen
die Skriptdateien des Web Parts aus. Einschalten lässt es sich mit einem
Befehl, einmal pro Tenant.

Öffnen Sie PowerShell 7 und führen Sie diese Zeilen aus. Ersetzen Sie
`contoso` durch Ihren Tenant-Namen. `Connect-SPOService` öffnet ein
Browserfenster für die Anmeldung.

```powershell
Install-PSResource Microsoft.Online.SharePoint.PowerShell -Scope CurrentUser
Connect-SPOService -Url "https://contoso-admin.sharepoint.com"
Set-SPOTenantCdnEnabled -CdnType Public -Enable $true
```

Wenn PowerShell eine Bestätigung verlangt, antworten Sie mit `Y`. Bis das
CDN aktiv ist, dauert es bis zu 15 Minuten. Sonst ändert sich nichts: Das
Web Part nutzt es von selbst.

Das Public CDN liefert nur Dateien aus freigegebenen Ordnern aus.
Standardmäßig sind das der Ordner, in dem SharePoint Web-Part-Skripte
ablegt, die Formatbibliothek und der Gestaltungsvorlagenkatalog, nie
Dokumentbibliotheken mit Ihren Inhalten.

### Schritt 4: Gästen Zugriff auf die Landingpage-Website geben

Gäste müssen die Landingpage-Website lesen können.

1. Gehen Sie im SharePoint Admin Center zu **Websites → Aktive Websites**,
   wählen Sie Ihre Landingpage-Website, öffnen Sie die Registerkarte
   **Einstellungen** und setzen Sie **Externe Dateifreigabe** mindestens auf
   **Vorhandene Gäste**.
2. Geben Sie die Landingpage-Website für Ihre Gäste frei. Am schnellsten
   geht das mit der Gruppe **Jeder**: **Einstellungen →
   Websiteberechtigungen → Website freigeben**, *Jeder* eingeben, **Lesen**
   wählen und **Hinzufügen** wählen.

Wählen Sie **Jeder**, nicht *Jeder außer externen Benutzern*: Die zweite
Gruppe schließt Gäste aus.

Findet die Suche *Jeder* nicht, blendet Ihr Tenant die Gruppe für Gäste
aus. Mit `Set-SPOTenant -ShowEveryoneClaim $true` im PowerShell-Fenster aus
Schritt 3 steht sie zur Verfügung. Damit erhalten Gäste auch Zugriff auf
jede andere Website, die für *Jeder* freigegeben ist. Prüfen Sie diese Liste
vorher, oder verwenden Sie stattdessen eine Sicherheitsgruppe mit Ihren
Gästen.

### Schritt 5: App zur Landingpage-Website hinzufügen

1. Öffnen Sie auf der Landingpage-Website **Einstellungen →
   Websiteinhalte**.
2. Wählen Sie **Neu → App**.
3. Wählen Sie unter **Aus Ihrer Organisation** die App **Guest Sponsor Info
   for Microsoft Entra B2B** und dann **Hinzufügen**.

Die App erscheint unter **Websiteinhalte**, und das Web Part steht im
Seiteneditor dieser Website zur Verfügung.

## Teil 2: Guest Sponsor API bereitstellen

Das Web Part braucht eine kleine Azure Function, die Guest Sponsor API, die
Sponsordaten für den Gast aus Microsoft Graph liest. Ein Installer richtet
sie in Ihrem Azure-Abonnement ein.

1. Öffnen Sie die [Azure Cloud Shell](https://shell.azure.com/) und wählen
   Sie **PowerShell**.
2. Fügen Sie diesen Befehl ein und drücken Sie die Eingabetaste:

   ```powershell
   & ([scriptblock]::Create((iwr 'https://raw.githubusercontent.com/workoho/spfx-guest-sponsor-info/main/azure-function/infra/install.ps1').Content))
   ```

3. Der Installer zeigt einen Code und eine Anmeldeadresse. Öffnen Sie die
   Adresse, geben Sie den Code ein und melden Sie sich mit Ihrem
   Administratorkonto an.
4. Beantworten Sie die Fragen: Abonnement, Ressourcengruppe, Azure-Region
   und Ihr SharePoint-Tenant-Name. Lassen Sie den Namen der Function App
   leer und übernehmen Sie für alles andere die Vorgaben.

Am Ende gibt der Installer zwei Werte aus. Kopieren Sie beide:

- **Guest Sponsor API Base URL**, zum Beispiel
  `https://guest-sponsor-info-xyz.azurewebsites.net`
- **Web Part Client ID**, eine GUID

Blockiert Ihre Organisation die Anmeldung per Code aus Punkt 3 oben, führen
Sie denselben Befehl in PowerShell 7 auf Ihrem eigenen Rechner aus. Dort
meldet er Sie über Ihren Browser an.

## Teil 3: Web Part zur Landingpage hinzufügen

1. Öffnen Sie die Landingpage, wählen Sie **Bearbeiten** und fügen Sie das
   Web Part **Guest Sponsor Info** weit oben auf der Seite ein.
2. Der **Setup-Assistent** öffnet sich. Wählen Sie **Guest Sponsor API**
   und fügen Sie die beiden Werte aus Teil 2 ein.
3. Veröffentlichen Sie die Seite.

Im Bearbeitungsmodus sehen Sie Beispielkarten von Sponsoren, sodass Sie das
Layout sofort prüfen können. Gäste sehen ihre eigenen Sponsoren.

Ob Gäste alles laden können, zeigt der Abschnitt **Gastzugänglichkeit** in
den Web-Part-Einstellungen (Zahnrad im Bearbeitungsmodus). Er prüft CDN,
Websiteberechtigungen und externe Freigabe und sagt, was zu tun ist, wenn
eine Prüfung fehlschlägt.

<figure class="doc-screenshot">
  <img src="{{ '/assets/images/my-sponsors-setup-wizard.jpg' | relative_url }}"
    alt="Schritt des Setup-Assistenten mit der Wahl zwischen Guest Sponsor API und Demo-Modus."
    class="doc-screenshot__img" data-zoomable>
  <figcaption class="doc-screenshot__caption">
    Der Setup-Assistent öffnet sich, wenn Sie das Web Part zum ersten Mal
    auf einer Seite einfügen.
  </figcaption>
</figure>

## Auf eine neue Version aktualisieren

Laden Sie die neue `guest-sponsor-info.sppkg` von der
[Release-Seite](https://github.com/workoho/spfx-guest-sponsor-info/releases)
herunter und laden Sie sie auf der Seite **Apps verwalten** erneut hoch, um
die alte Datei zu ersetzen. Zeigt **Websiteinhalte** auf der
Landingpage-Website danach ein Update für die App an, wenden Sie es an. Die
Web-Part-Einstellungen zeigen einen Link, sobald ein neues Release
erschienen ist.

## Weitere Details

Diese Seite zeigt einen Weg der Installation. Die
[Setup-Referenz]({{ '/de/setup/' | relative_url }}) erklärt die
Entscheidungen hinter jedem Schritt und die Alternativen, etwa einen
App-Katalog auf Websitesammlungsebene statt des Public CDN, die
Bereitstellung von einer Privileged Access Workstation oder die genauen
Azure-Rollen für einen Rollout mit minimalen Rechten.

Wenn Sie nicht weiterkommen, finden Sie Hilfe unter
[Support]({{ '/de/support/' | relative_url }}).
