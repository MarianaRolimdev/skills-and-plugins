---
name: pbi-backlog
description: Use when writing the technical backlog PBI. Produces a concise plain-text technical update with completed items, changes, tests, the PR reference only, and remaining work.
---

# PBI Backlog

## Language
Write the backlog update and explanations in English unless the user explicitly requests another language.

## Rules
- Include every meaningful technical action completed for the PBI. Do not summarize away technical work that is needed to reproduce, review or deploy the change.
- Be proportional: simple work 6-10 lines; complex work may use up to 20 lines or the number of lines needed to cover all confirmed technical work without repetition.
- Use plain text without asterisks, bold or italic formatting, including for completed items.
- Include the technical detail that matters: solution names, versions, environments, import type, publication, components, workflow names, workflow steps, entities, fields, plugin steps, web resources, URLs, configuration changes and exact test outcomes.
- For workflow changes, identify each affected workflow, whether it was activated or deactivated, the affected language branches or steps, the old and new behaviour, and any temporary state change used during the edit.
- For solution work, identify the solution, its DEV/UAT state, managed or unmanaged export/import, publication status, and any dependencies or blockers that were actually observed.
- For testing, record the test record, recipient, workflow execution method, email status, delivery result, and link or document validation. Distinguish "created", "submitted", "sent", "delivered" and "received".
- Mention the PR number or link only. No commits, branches or file lists.
- Tests: unit, mocked, integration, UAT or regression, with environment and result.
- Remaining: exact pending items and blockers.
- Never invent. If a fact is missing, omit it.
- Put literal technical identifiers in plain ASCII double quotes; never use backticks or code formatting.
- Do not use em dashes.

## Output format
```
## Done
- <completed item>
- <completed item>

## Technical changes
- <component, solution or behaviour changed>

## Tests
- <test type, environment and result>

## PR
- <PR number or link only>

## Remaining
- <pending item or None>
```

Omit a section only when it has no confirmed content. Keep the same order.
