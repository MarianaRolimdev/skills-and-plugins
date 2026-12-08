---
name: pbi-session-summary
description: Generate a concise English PBI description from the work completed in the current session, including implementation, tests, investigation, commits, PR updates, validation and remaining blockers.
---

# PBI Session Summary

Use when the user asks for a description of what was done in a PBI after a coding, debugging, investigation, testing or PR session.

## Rules

- Use only work demonstrated in the current session and confirmed case context.
- Write in professional English unless the user requests another language.
- Use plain text consistently; do not use asterisks, bold, italics, code formatting or other typography that changes the appearance of letters.
- Put file extensions and short technical tokens such as .trx in double quotes, for example ".trx".
- Describe completed work in past tense.
- Include the functional change, technical investigation, tests performed, PR/commit status and remaining validation.
- Distinguish completed validation from planned or blocked validation.
- Do not invent test results, commit IDs, PR numbers, dates or deployment status.
- Do not include irrelevant chat administration or repeated explanations.
- Keep the result ready to paste into an Azure DevOps PBI.

## Output format

```md
## Work Completed

- ...

## Technical Changes

- ...

## Testing and Validation

- ...

## Source Control and PR

- ...

## Remaining Actions

- ...
```

Omit sections that have no confirmed content. If validation is blocked, state the exact blocker and the next action.
