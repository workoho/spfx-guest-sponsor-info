---
id: 20261210-keep-azd-deployment-stacks-with-delete
status: accepted
tags: [infra]
rule: .claude/rules/deployment-stacks.md
---

# Keep azd deployment stacks that delete unmanaged resources

## Context

Both `azure.yaml` files deploy through azd deployment stacks with
`actionOnUnmanage.resources: delete`, `resourceGroups: detach` and no deny
settings. A review against Workoho's draft `azure-infrastructure` skill on
2026-12-10 found no record of this choice. Optional parts of the template
(Azure Maps, the monitoring stack, the Failure Anomalies rule) are switched by
parameters, so a customer turning one off removes its resources from the
template.

## Decision

Keep deployment stacks with `resources: delete`, `resourceGroups: detach` and
`denySettings.mode: none` in both `azure.yaml` files.

## Consequences

Turning off an optional part deletes its resources on the next provision,
including Log Analytics data when monitoring is disabled; release notes and the
deployment docs must say so. Resources the template no longer declares are
cleaned up without manual work. Admins can still change resources in the portal,
since nothing is denied. The rule in `.claude/rules/deployment-stacks.md` keeps
the two files in step.
