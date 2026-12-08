---
name: token-efficient-dev-workflow
description: "For coding, debugging, PRs, deployment checks. Forces minimal context usage: 3-bullet define, 7-bullet plan, inspect only relevant files, small safe changes."
---

# Token Efficient Development Workflow

## When to use
Coding, debugging, PR preparation, deployment checks, technical investigation, implementation tasks.

## Rules
- Be concise. Do not repeat previous context.
- Inspect only relevant files (structure first, then open what matters).
- Prefer small, safe, reversible changes. Do not rewrite unrelated code.
- Before changing code: state plan in max 7 bullets.
- After changing code: changed files, summary, verification, risks, next step.

## Workflow

### 1. Define
Restate the task in max 3 bullets.

### 2. Plan
Short plan in max 7 bullets. Mention assumptions.

### 3. Implement
Smallest safe change. Inspect only relevant files.

### 4. Verify
Run or suggest relevant checks. If cannot run, explain why.

### 5. Handoff
Summarise changed files, what was changed, what was not changed, risks, next step.
