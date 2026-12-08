---
name: session-summary
description: Use to summarize the current session with maximum token reduction: compact facts only, no chat history or logs. Lists skills, agents, commands and files changed so another session can reproduce the context.
---

# Session Summary

## Goal
Produce a concise transfer document of the current session work so another session or project can reproduce it without re-reading the full chat.

## Rules
- Read only what is demonstrated in the current session. Do not invent.
- List skills created, modified, or deleted.
- List agents created or modified with their mode.
- List commands added or changed in configuration.
- List files created or edited with full paths.
- Keep it concise, proportional to session complexity.
- Put literal technical identifiers in plain ASCII double quotes; never use backticks around them in the output.

## Output format
```
## Session
<name> | <date>

## Skills created
- <name>: <one-line purpose>

## Skills modified
- <name>: <what changed>

## Agents created
- <name> (subagent): <one-line purpose>

## Commands added or changed
- /<name>: <purpose>

## Files created or edited
- <path>: <what>

## Configuration changed
- <configuration file>: <what>

## Reproduction steps
1. Load or refresh definitions if required by the target runtime.
2. ...
```
