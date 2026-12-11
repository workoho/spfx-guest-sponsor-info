#!/usr/bin/env bash
# Copyright 2026 Workoho GmbH <https://workoho.com>
# Author: Julian Pawlowski <https://github.com/jpawlowski>
# Licensed under PolyForm Shield License 1.0.0 <https://polyformproject.org/licenses/shield/1.0.0>
#
# Guided SPFx version upgrade.
#
# Usage:
#   scripts/upgrade-spfx.sh
#   scripts/upgrade-spfx.sh --upgrade-latest
#   scripts/upgrade-spfx.sh <new-spfx-version>
#
# Example:
#   scripts/upgrade-spfx.sh
#   scripts/upgrade-spfx.sh --upgrade-latest
#   scripts/upgrade-spfx.sh 1.25.0
#
# SPFx is NOT upgraded with 'npm update'. The @microsoft/sp-* packages form a
# tightly coupled suite that must all move to exactly the same version at once,
# together with React, the build rig and the config files the generator owns.
#
# This script checks the preconditions and writes Microsoft's upgrade report
# (CLI for Microsoft 365, `m365 spfx project upgrade`). Applying the report
# stays a person's step: it has to be read against this solution's own code.

set -euo pipefail

# Always run from the repository root so npm scripts resolve correctly.
cd "$(dirname "${BASH_SOURCE[0]}")/.."

# shellcheck source=scripts/colors.sh
source "$(dirname "${BASH_SOURCE[0]}")/colors.sh"

header() {
  echo "${C_BLD}═══════════════════════════════════════════════════════════${C_RST}"
  echo "${C_BLD}  $*${C_RST}"
  echo "${C_BLD}═══════════════════════════════════════════════════════════${C_RST}"
  echo ""
}

step() {
  echo "${C_CYN}[ $1 ]${C_RST} $2"
}

ok() {
  echo "  ${C_GRN}✓${C_RST} $*"
}

fail() {
  echo "  ${C_RED}ERROR:${C_RST} $*" >&2
}

NEW_VERSION="${1:-}"

CURRENT_CONFIG_SPFX="$(node -p "require('./package.json').config?.spfxVersion || ''")"
CURRENT_DEP_SPFX="$(node -p "require('./package.json').dependencies['@microsoft/sp-core-library'] || ''")"

if [[ -z "${CURRENT_CONFIG_SPFX}" ]]; then
  fail "package.json config.spfxVersion is not set."
  important "Add ${C_BLD}config.spfxVersion${C_RST} to ${C_BLD}package.json${C_RST} before running this script."
  exit 1
fi

if [[ "${CURRENT_CONFIG_SPFX}" != "${CURRENT_DEP_SPFX}" ]]; then
  fail "package.json is inconsistent."
  important \
    "config.spfxVersion=${CURRENT_CONFIG_SPFX}" \
    "@microsoft/sp-core-library=${CURRENT_DEP_SPFX}" \
    "" \
    "Align them first, then rerun ${C_BLD}scripts/upgrade-spfx.sh${C_RST}."
  exit 1
fi

if [[ -z "${NEW_VERSION}" ]]; then
  LATEST_SPFX="$(npm view @microsoft/sp-core-library version 2>/dev/null || true)"
  if [[ -z "${LATEST_SPFX}" ]]; then
    fail "Could not fetch latest SPFx version from npm."
    hint "Check your network connection and run again."
    exit 1
  fi

  header "SPFx version check"
  echo "  Current (package.json config.spfxVersion): ${CURRENT_CONFIG_SPFX}"
  echo "  Latest  (@microsoft/sp-core-library):      ${LATEST_SPFX}"
  echo ""

  if [[ "${CURRENT_CONFIG_SPFX}" == "${LATEST_SPFX}" ]]; then
    ok "You are up to date."
    hint "No action needed."
  else
    important "A newer SPFx version is available: ${CURRENT_CONFIG_SPFX} -> ${LATEST_SPFX}"
    next_steps \
      "${C_BLD}scripts/upgrade-spfx.sh ${LATEST_SPFX}${C_RST}         # upgrade to latest" \
      "${C_BLD}scripts/upgrade-spfx.sh <version>${C_RST}      # choose specific target" \
      "${C_BLD}npm view @microsoft/sp-core-library versions${C_RST} # list available versions"
  fi
  exit 0
fi

if [[ "${NEW_VERSION}" == "--upgrade-latest" ]]; then
  LATEST_SPFX="$(npm view @microsoft/sp-core-library version 2>/dev/null || true)"
  if [[ -z "${LATEST_SPFX}" ]]; then
    fail "Could not fetch latest SPFx version from npm."
    hint "Check your network connection and run again."
    exit 1
  fi

  if [[ "${CURRENT_CONFIG_SPFX}" == "${LATEST_SPFX}" ]]; then
    ok "Already up to date (${CURRENT_CONFIG_SPFX}). Nothing to upgrade."
    exit 0
  fi

  hint "Auto mode: upgrading from ${CURRENT_CONFIG_SPFX} to latest ${LATEST_SPFX}."
  NEW_VERSION="${LATEST_SPFX}"
fi

# Strip leading 'v' if provided.
NEW_VERSION="${NEW_VERSION#v}"

header "SPFx upgrade guide -> ${NEW_VERSION}"

# ── Step 1: Check for a clean working tree ────────────────────────────────
step "1/6" "Checking working tree..."
if ! git diff --quiet || ! git diff --cached --quiet; then
  fail "You have uncommitted changes. Commit or stash them first."
  exit 1
fi
ok "Working tree is clean."
echo ""

# ── Step 2: Verify the target SPFx version exists on npm ─────────────────
step "2/6" "Verifying SPFx ${NEW_VERSION} exists on npm..."
if ! npm view "@microsoft/sp-core-library@${NEW_VERSION}" version >/dev/null 2>&1; then
  fail "@microsoft/sp-core-library@${NEW_VERSION} not found on npm."
  hint "Check available versions: ${C_BLD}npm view @microsoft/sp-core-library versions${C_RST}"
  exit 1
fi
ok "Version ${NEW_VERSION} exists."
echo ""

# ── Step 3: Check Node.js compatibility ──────────────────────────────────
step "3/6" "Node.js compatibility..."
echo "  Current Node: $(node --version)"
echo "  → Check the SPFx ${NEW_VERSION} release notes for the required Node range:"
echo "    https://learn.microsoft.com/sharepoint/dev/spfx/compatibility"
echo "  If a different Node version is required, update:"
echo "    - .devcontainer/devcontainer.json  (NODE_VERSION build arg)"
echo "    - .devcontainer/Dockerfile         (NODE_VERSION ARG default)"
echo "    - package.json                     (engines.node field)"
echo "    - .github/workflows/release.yml    (node-version)"
echo "    - .tool-versions"
echo ""

# ── Step 4: Microsoft's upgrade report ───────────────────────────────────
# Microsoft's upgrade guidance for each SPFx release points at this report
# (release notes, "Upgrading projects"). It lists every package, override and
# config file the target version changes, React and its types included, and
# changes nothing itself. A package list kept here would miss what a release
# adds: 1.24 moved React to 18.3.1 and added three overrides.
step "4/6" "Generating the upgrade report for ${NEW_VERSION}..."
REPORT="temp/spfx-upgrade-${NEW_VERSION}.md"
mkdir -p temp
if ! npx --yes -p @pnp/cli-microsoft365@latest \
  m365 spfx project upgrade --toVersion "${NEW_VERSION}" --shell bash --output md >"${REPORT}"; then
  fail "CLI for Microsoft 365 could not create the report (see ${REPORT})."
  hint "A brand-new SPFx release can take a few days to reach the CLI."
  exit 1
fi
ok "Report written to ${C_BLD}${REPORT}${C_RST}."
echo ""
if grep -q '^## Summary' "${REPORT}"; then
  sed -n '/^## Summary/,$p' "${REPORT}"
else
  # No findings: the CLI writes a single line instead of a report.
  cat "${REPORT}"
fi
echo ""

npm pkg set "config.spfxVersion=${NEW_VERSION}" >/dev/null
ok "package.json config.spfxVersion set to ${NEW_VERSION}."
echo ""

# ── Step 5: What the report leaves out ───────────────────────────────────
step "5/6" "Pins the report does not cover..."
# The report moves only packages the generator scaffolds. These two follow
# the SPFx packages instead, so read the versions the target release uses.
RIG_TS="$(npm view "@microsoft/spfx-web-build-rig@${NEW_VERSION}" dependencies.typescript 2>/dev/null || true)"
RUSHSTACK_ESLINT="$(npm view "@microsoft/eslint-config-spfx@${NEW_VERSION}" dependencies.@rushstack/eslint-config 2>/dev/null || true)"
echo "  typescript               ${RIG_TS:-?} (what @microsoft/spfx-web-build-rig ${NEW_VERSION} compiles with)"
echo "  @rushstack/eslint-config ${RUSHSTACK_ESLINT:-?} (what @microsoft/eslint-config-spfx ${NEW_VERSION} depends on)"
echo ""
next_steps \
  "Apply the report, keeping this solution's own code and settings:" \
  "  - run the commands under ${C_BLD}Execute script${C_RST}" \
  "  - make the edits under ${C_BLD}Modify files${C_RST} (.yo-rc.json, tsconfig.json, ...)" \
  "  - set typescript and @rushstack/eslint-config to the versions above" \
  "  - move the SPFx holds and comments in ${C_BLD}.github/renovate.json5${C_RST}" \
  "Read the release notes for code changes the report cannot see:" \
  "  https://learn.microsoft.com/sharepoint/dev/spfx/release-${NEW_VERSION}"

# ── Step 6: Verify the build ─────────────────────────────────────────────
step "6/6" "Verify the upgrade..."
next_steps \
  "Run the full build and test suite:" \
  "${C_BLD}npm test${C_RST}" \
  "${C_BLD}npm run lint${C_RST}" \
  "${C_BLD}npm run build${C_RST}  # produces the .sppkg" \
  "" \
  "If everything passes, stage the files the report changed, by name:" \
  "${C_BLD}git status --short${C_RST}" \
  "${C_BLD}git add package.json package-lock.json <files under Modify files>${C_RST}" \
  "${C_BLD}git commit -m \"build: upgrade SPFx to ${NEW_VERSION}\"${C_RST}"

ok "Upgrade preparation complete. Manual steps remain (see hints/next steps above)."
