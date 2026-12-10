#!/usr/bin/env bash
# Copyright 2026 Workoho GmbH <https://workoho.com>
# Author: Julian Pawlowski <https://github.com/jpawlowski>
# Licensed under PolyForm Shield License 1.0.0 <https://polyformproject.org/licenses/shield/1.0.0>

set -euo pipefail

# Always run from repository root so relative paths resolve reliably.
cd "$(dirname "${BASH_SOURCE[0]}")/.."

# shellcheck source=scripts/colors.sh
source "$(dirname "${BASH_SOURCE[0]}")/colors.sh"

# Resource type data and linter results depend on the Bicep version: an older
# CLI flags current API versions as unknown (BCP081). mise.toml pins the
# version, and CI installs exactly that pin through mise; locally the pin is
# the minimum, so a newer az bicep without mise still passes. The sed reads the
# one-line form `"github:Azure/bicep" = "<version>"`, so the script needs no
# mise.
REQUIRED_BICEP_VERSION="$(sed -n 's/^"github:Azure\/bicep" *= *"\([^"]*\)".*/\1/p' mise.toml)"
if [[ -z "${REQUIRED_BICEP_VERSION}" ]]; then
  echo "${C_RED}✗${C_RST} No ${C_CYN}\"github:Azure/bicep\" = \"<version>\"${C_RST} line found in mise.toml."
  exit 1
fi

# Prefer the standalone Bicep CLI that mise.toml pins; fall back to the one
# bundled with Azure CLI. A mise shim with no version configured fails its
# version command and is skipped.
if command -v bicep >/dev/null 2>&1 &&
  version_output="$(bicep --version 2>/dev/null)"; then
  BICEP=(bicep)
  FILE_FLAG=()
elif command -v az >/dev/null 2>&1 && version_output="$(az bicep version 2>/dev/null)"; then
  BICEP=(az bicep)
  # az bicep takes the input file as --file, the standalone CLI positionally.
  FILE_FLAG=(--file)
else
  echo "${C_RED}✗${C_RST} No Bicep CLI found (standalone bicep or az bicep)."
  next_steps "Run ${C_BLD}mise install${C_RST} and retry ${C_BLD}npm run lint:bicep${C_RST}."
  exit 1
fi

# Output looks like "Bicep CLI version 0.49.2 (b34271ac51)"; keep the number.
bicep_version="$(grep -Eo '[0-9]+\.[0-9]+\.[0-9]+' <<<"${version_output}" | head -n 1 || true)"
# sort -V puts the lower version first; anything below the minimum fails.
if [[ -z "${bicep_version}" ]] ||
  [[ "$(printf '%s\n%s\n' "${REQUIRED_BICEP_VERSION}" "${bicep_version}" | sort -V | head -n 1)" != "${REQUIRED_BICEP_VERSION}" ]]; then
  echo "${C_RED}✗${C_RST} Bicep CLI ${C_CYN}${bicep_version:-unknown}${C_RST} is older than ${C_CYN}${REQUIRED_BICEP_VERSION}${C_RST}."
  next_steps "Run ${C_BLD}mise install${C_RST} (or ${C_BLD}az bicep install --version v${REQUIRED_BICEP_VERSION}${C_RST})."
  exit 1
fi

if [[ $# -gt 0 ]]; then
  # lint-staged appends the staged file list to the command. Keep only .bicep
  # files so accidental extra arguments do not break az bicep lint.
  BICEP_FILES=()
  for file in "$@"; do
    if [[ "$file" == *.bicep ]]; then
      BICEP_FILES+=("$file")
    fi
  done
else
  # A read loop instead of mapfile, which macOS /bin/bash 3.2 does not have.
  BICEP_FILES=()
  while IFS= read -r file; do
    BICEP_FILES+=("$file")
  done < <(find azure-function/infra -type f -name '*.bicep' | sort)
fi

if [[ ${#BICEP_FILES[@]} -eq 0 ]]; then
  echo "${C_RED}✗${C_RST} No Bicep files found under azure-function/infra."
  exit 1
fi

# Linter diagnostics look like "<file>(<line>,<col>) : Warning <rule>: ...".
# bicep lint exits 0 on warnings, so match them explicitly. Other stderr lines
# (e.g. "a new Bicep release is available") are not diagnostics.
DIAGNOSTIC_PATTERN='\) : (Warning|Error) '

FMT_DIR="$(mktemp -d)"
trap 'rm -rf "${FMT_DIR}"' EXIT

failures=0
echo "${C_BLD}Checking ${#BICEP_FILES[@]} Bicep file(s): lint, build, format...${C_RST}"
for file in "${BICEP_FILES[@]}"; do
  echo "  ${C_CYN}•${C_RST} ${file}"

  if ! lint_output="$("${BICEP[@]}" lint ${FILE_FLAG[@]+"${FILE_FLAG[@]}"} "${file}" 2>&1)"; then
    printf '%s\n' "${lint_output}"
    failures=$((failures + 1))
  elif grep -Eq "${DIAGNOSTIC_PATTERN}" <<<"${lint_output}"; then
    grep -E "${DIAGNOSTIC_PATTERN}" <<<"${lint_output}"
    failures=$((failures + 1))
  fi

  if ! build_output="$("${BICEP[@]}" build ${FILE_FLAG[@]+"${FILE_FLAG[@]}"} "${file}" --stdout 2>&1 >/dev/null)"; then
    echo "    ${C_RED}✗${C_RST} build failed"
    printf '%s\n' "${build_output}"
    failures=$((failures + 1))
  fi

  # The formatted copy keeps the file name so bicepconfig.json discovery and
  # error messages stay meaningful; only its directory differs.
  formatted="${FMT_DIR}/${file//\//_}"
  if ! "${BICEP[@]}" format ${FILE_FLAG[@]+"${FILE_FLAG[@]}"} "${file}" --outfile "${formatted}" >/dev/null 2>&1; then
    echo "    ${C_RED}✗${C_RST} format failed"
    failures=$((failures + 1))
  elif ! diff -q "${file}" "${formatted}" >/dev/null; then
    echo "    ${C_RED}✗${C_RST} not formatted — run: bicep format ${file}"
    diff -u "${file}" "${formatted}" | head -40 || true
    failures=$((failures + 1))
  fi
done

if [[ ${failures} -gt 0 ]]; then
  echo "${C_RED}✗${C_RST} Bicep checks failed (${failures} problem(s))."
  exit 1
fi

echo "${C_GRN}✓${C_RST} Bicep lint, build, and format passed for all infra templates."
