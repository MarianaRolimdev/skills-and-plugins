# Skills and Plugins

A personal library of AI skills, agents, and plugins focused on automation, productivity, reusability, integration, and experimentation with artificial intelligence. 

## Available skills

- ["known-deprecations"](skills/known-deprecations/SKILL.md) — Summarize known deprecations for a customer.
- ["pbi-backlog"](skills/pbi-backlog/SKILL.md) — Write a concise, evidence-based technical backlog update.
- ["pbi-session-summary"](skills/pbi-session-summary/SKILL.md) — Summarize completed session work for a product backlog item.
- ["session-name"](skills/session-name/SKILL.md) — Name a new or resumed session.
- ["session-summary"](skills/session-summary/SKILL.md) — Prepare a concise session handoff.
- ["token-efficient-dev-workflow"](skills/token-efficient-dev-workflow/SKILL.md) — Keep development work focused and verifiable.

More content will be added after review of its origin, dependencies and suitability for public sharing.

## Install a skill in OpenCode

1. Select the branch containing the skill, then use "Code" and "Download ZIP" on GitHub. Extract the downloaded archive.
2. Find the desired directory under "skills/". Keep its "SKILL.md" and any supporting files together.
3. Copy that entire skill directory into the OpenCode global skills directory:
   - Windows: "%USERPROFILE%\.config\opencode\skills\<skill-name>".
   - macOS or Linux: "~/.config/opencode/skills/<skill-name>".
4. If a directory with that name already exists, compare the two versions before replacing anything. Do not overwrite an existing skill without deciding which version to keep.
5. In OpenCode, ask the assistant to use the skill by name. If it is not discovered, check the installed OpenCode version's instructions for refreshing skills.

Installation for other AI tools may use different directories or packaging. Check the target tool's documentation and the skill's dependencies before copying it.

## Structure

- "skills/": reusable skill workflows.
- "agents/": planned location for reusable agent profiles, where available.
- "plugins/": planned location for plugin packages, where available.

No license has been selected yet.
