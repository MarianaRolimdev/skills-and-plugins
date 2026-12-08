---
name: session-name
description: Use when opening, starting, resuming, or naming a chat/session. Generate a concise English session name with the client and topic, marking resumed work as a continuation when appropriate.
---

# Session Name

## Goal
Generate a concise chat name at the start of a session, when resuming an existing case, or when the user asks to name the session. The name should make the client and current topic easy to recognize later.

## Rules
- Output exactly one name in English, title case, normally 4-9 words.
- Include the client name/acronym and a concise description of the current topic whenever known.
- If this session resumes work on the same ongoing topic, start with "Continuation". If it is a new or unrelated topic, do not use that prefix.
- Prefer clear activity/topic wording over generic labels such as "Work" or "Discussion".
- No emojis or code formatting. Do not wrap the whole session name in quotation marks; if it contains a literal technical identifier, use plain ASCII double quotes for that identifier.
- Do not invent details not demonstrated in the session.
- Keep the same-context topic recognizable across sessions; use "Continuation" for a resumed session rather than inventing a new objective.

## Output format
<Session Name>

## Examples
- Continuation Contoso Connection Security Review
- Contoso Connection Security Investigation
- Continuation Fabrikam Production Deployment
- PBI Skills And Client Agents
- Example Workflow Investigation
