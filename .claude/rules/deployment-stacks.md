---
paths:
  - "azure.yaml"
  - "azure-function/infra/azure.yaml"
---

# azd deployment stacks

- Keep `deploymentStacks` with `actionOnUnmanage.resources: delete`, `resourceGroups: detach`
  and `denySettings.mode: none` identical in both `azure.yaml` files.
- When a change removes a resource from the template or makes it optional, say in the release
  notes that the next provision deletes it.

Source: docs/decisions/20261210-keep-azd-deployment-stacks-with-delete.md
