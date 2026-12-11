# Security Assessment

This document summarizes the current security posture, trust assumptions, and
residual risk of the recommended Guest Sponsor Info deployment model:
SharePoint Framework web part plus the companion Azure Function proxy.

It is aligned with the current implementation in the repository, especially the
Azure Function request validation, follow-up presence and photo authorization,
and the documented deployment flow.

## Executive Summary

Overall risk level for the recommended production deployment: Low.

The main reason the risk stays low is that privileged Microsoft Graph access is
kept server-side inside your Azure subscription. Guest users and browsers do
not receive Graph application permissions, stored secrets, or arbitrary read
access to directory data. The Azure Function returns only caller-scoped sponsor
data after Azure App Service Authentication validates the request.

Residual risk is not zero. The main remaining exposure is the Azure Function's
server-side application permissions and any admin changes that weaken EasyAuth,
CORS, SharePoint page access, or Azure RBAC around the deployed resources.

## Security Model

- The SPFx web part has no Microsoft Graph permissions of its own.
- The browser acquires a bearer token only for the EasyAuth App Registration
  behind the Azure Function.
- Azure App Service Authentication rejects unauthenticated requests before
  function code runs.
- In production, the function performs additional claim checks on the validated
  EasyAuth principal:
  - `tid` must match `TENANT_ID`
  - `aud` must match `ALLOWED_AUDIENCE`
  - `appid` or `azp` must match the SharePoint Online Web Client
    Extensibility application
- The function identifies the caller only from EasyAuth headers. It does not
  accept a user ID for sponsor lookup from query parameters or request bodies.
- Microsoft Graph is called only from the Azure Function by using its
  system-assigned Managed Identity.

## Primary Controls

- No stored credentials: Graph access uses Managed Identity, not client
  secrets or certificates.
- Caller-scoped sponsor lookup: the function returns only sponsors of the
  EasyAuth-authenticated caller OID.
- Defense in depth on client authorization: production requests are validated
  not only for tenant and audience, but also for the expected Microsoft-managed
  SharePoint client application.
- Scoped follow-up authorization: presence and photo requests use a short-lived
  HMAC-signed `X-Presence-Token` when available. If the token is missing or
  invalid, the function falls back to a live sponsor lookup and fails safe.
- Unauthorized ID filtering: the presence endpoint silently drops IDs that are
  outside the caller's authorized sponsor set. The photo endpoint denies access
  when the requested `userId` is not authorized.
- CORS restriction: responses are scoped to the tenant's SharePoint origin.
- Redacted logging: caller OIDs and client IPs are redacted in diagnostics.
  Correlation IDs and reason codes support troubleshooting without exposing raw
  tokens or full GUIDs.
- Rate limiting: anonymous callers are always limited per IP. Authenticated
  per-user limits can be enabled per endpoint as an incident-response measure.
- Safe degradation: missing optional Graph permissions do not widen access.
  The function returns empty presence data or skips optional filtering instead
  of leaking additional information.

## Web Part Delivery Surface

How the bundle is delivered does not materially change the runtime trust model.
Whether you install through AppSource, a Tenant App Catalog, or a Site
Collection App Catalog, the sensitive data path still begins only at the Azure
Function boundary.

- The web part bundle is client-side JavaScript and is expected to be
  downloadable by users who can render the page. When guest access requires the
  Office 365 Public CDN, the compiled bundle is intentionally served as a
  public static asset.
- This is acceptable because the bundle contains no secrets, Graph application
  permissions, or tenant data by design.
- This also means the client bundle must never be treated as secret storage.
  Future changes should not place secrets, internal-only endpoints, or private
  tokens in web part properties or front-end code.

## Inline Address Map

The inline address map no longer needs a client-side key. The Azure Function
geocodes the address and renders the static map with its Managed Identity
(Azure Maps Search and Render Data Reader on the account), and the Azure Maps
account has key authentication disabled.

- `getAddressMap` takes a sponsor ID, not an address, and reads the address
  from Graph, so a signed-in user cannot use it to geocode arbitrary input on
  the customer's Azure Maps account.
- It serves only the caller's direct sponsors, never a manager. On every
  request it refuses disabled accounts, resource accounts and sponsors
  without any active plan, which `getGuestSponsors` withholds under every
  filter. With a presence token it serves only the sponsors whose address
  the caller actually received.
- The token is optional, and the license and mailbox filters are chosen by
  the caller's query string, so they are not mirrored. One edge case is
  therefore served without a token but never returned by `getGuestSponsors`,
  and only when MailboxSettings.Read is granted: an enabled direct sponsor
  whose mailbox purpose is anything but `user` or `linked` and whose active
  plans include no Exchange plan.
- Rendered maps are cached per Function worker for a day, which bounds the
  Azure Maps transactions per distinct address.

## Residual Risks And Assumptions

### Managed Identity Permissions

`User.Read.All` is required on the Azure Function's Managed Identity. Optional
permissions such as `Presence.Read.All`, `MailboxSettings.Read`, and
`TeamMember.Read.All` increase feature coverage, but they also widen the data
the function could query if the function code or Azure control plane were
compromised.

This is still preferable to granting guests direct directory roles, but it is
the main residual privilege concentration in the design.

### Production Configuration Must Stay Intact

The documented authorization model assumes all of the following remain true in
production:

- EasyAuth stays enabled on the Function App and bound to the intended App
  Registration.
- `TENANT_ID` and `ALLOWED_AUDIENCE` are configured correctly. The claim
  checks themselves run in Azure regardless of app settings; `LOCAL_DEV_MODE`
  has no effect there.
- SharePoint pre-authorization for silent token acquisition remains configured.
- Azure RBAC on the Function App, Storage Account, App Registration, Log
  Analytics workspace, and Application Insights stays restricted to trusted
  admins.

`PRESENCE_TOKEN_SECRET` is recommended because it keeps follow-up presence and
photo authorization stateless and tightly scoped. If it is absent, the design
does not become insecure, but the function must re-check sponsor membership via
Graph for those follow-up calls.

### SharePoint Access Still Matters

This solution does not replace SharePoint access control. Anyone who can load
the guest landing page can load the client bundle. Whether a user can see the
rendered sponsor data still depends on the page's actual SharePoint permission
model and external sharing configuration.

### Logs Stay In Your Subscription

Application Insights and Log Analytics stay in your Azure subscription and are
not accessible to Workoho, but they still contain operational metadata such as
redacted caller identifiers, reason codes, version mismatch warnings, and rate
limit events. Access to those workspaces should therefore be limited and their
retention should follow your internal policy.

### Rate Limiting Is Not DDoS Protection

The built-in throttling is an in-memory, per-instance safeguard. It helps with
accidental hammering, anonymous probing, and targeted abuse response, but it is
not a replacement for broader network-layer protections such as WAF, Front
Door, or upstream rate controls.

## Artifact Integrity

All release artifacts are published through the GitHub Actions release workflow
(`release.yml`). Three complementary controls protect release artifacts through
the complete delivery chain from source to Azure:

**SHA256 checksums** — a `checksums.txt` file is published with every release.
For Flex Consumption releases, the workflow publishes the function package as
`released-package.zip`, which is the same immutable asset used by the native
`onedeploy` path in Bicep. Deployers can verify that package manually;
see [operations.md](operations.md) for the commands.

**Sigstore build-provenance attestations** — the CI workflow uses
`actions/attest-build-provenance` to publish a cryptographic attestation for
all three release ZIPs (`.sppkg`, function, infra) to GitHub's attestation
store (backed by the Sigstore Rekor transparency log). The attestation ties
each artifact hash to the Actions run and the tagged source commit, and can be
verified offline using the GitHub CLI.

**SBOM attestation + dual-format publication** — `microsoft/sbom-tool` generates
two SBOMs for the Azure Function package (all bundled npm dependencies): SPDX
2.2 for broad ecosystem compatibility and SPDX 3.0 for newer tooling and policy
engines. `actions/attest` ties the SPDX 2.2 SBOM to `released-package.zip` via a
Sigstore attestation. The SPDX 3.0 SBOM is published as a release asset for
forward compatibility without blocking releases on the current attestation size
limit.

Together these controls ensure that only artifacts produced by the CI workflow
from an auditable commit can be deployed through the standard installer path.
A release assembled manually (without going through CI) would not carry valid
Sigstore attestations.

**Installer integrity** — `install.ps1` downloads both the infra ZIP and
`checksums.txt` from the same GitHub release and verifies the SHA256 hash
before extracting. A hash mismatch aborts the installation with an error.
The download URLs in `install.ps1` and `install.sh` are stamped with the
concrete release tag during the version-stamping step, so they point to a
specific, immutable GitHub Release asset rather than the mutable `main` branch.
The standard Flex deployment path then points the native `onedeploy` resource
at the immutable `released-package.zip` release asset instead of running a
custom upload script inside the Bicep deployment.

**Runtime source after publish** — GitHub is only the source for the OneDeploy
publish operation. Once published, Azure Functions copies `released-package.zip`
into the configured deployment container in the storage account, and restarts or
scale-out events use that stored package from Azure Storage rather than pulling
the ZIP from GitHub again. This means GitHub availability matters for new
deployments, but steady-state runtime depends on the deployment container.

## Recommended Hardening Actions

- Deploy through the provided Bicep and installer flow rather than replacing
  EasyAuth with ad-hoc request handling.
- Keep CORS narrowed to the tenant's SharePoint origin.
- Grant only the optional Graph permissions you actually use.
- Restrict Azure RBAC around the Function App, App Registration, and log
  resources to a small set of trusted admins.
- Treat all client-side configuration as public.
- Monitor for repeated `401`, `403`, `429`, `PHOTO_ACCESS_DENIED`, and
  `client-validation-failed` events.
- Reassess the deployment after tenant-wide authentication, App Registration,
  or external-sharing changes.

## Related Documents

- [architecture.md](architecture.md#azure-function) for the detailed runtime
  flow and authorization behavior
- [privacy-policy.md](privacy-policy.md) for data processing and Graph
  permission scope
- [deployment.md](deployment.md) for admin setup responsibilities and required
  roles
- [telemetry.md](telemetry.md) for Customer Usage Attribution and opt-out

## Report A Security Issue

For responsible disclosure of potential vulnerabilities in this solution,
contact [security@workoho.com](mailto:security@workoho.com).

For non-security privacy inquiries, use
[privacy@workoho.com](mailto:privacy@workoho.com).
