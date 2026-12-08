# Customer Deployment Guide

## Purpose

Find the deployment approach and relevant solutions for each active customer.

## How to use this guide

Use the customer chapter for the general deployment process. Record each deployment in its Azure DevOps work item or the agreed alternative, using the separate deployment template.

## Customer chapters

### Customer Name

Immediately after the customer title, add a brief one- or two-sentence introduction describing the general deployment approach. It must appear before subsection N.1. Put caveats, verification limits, conflicts and approval details in the tables or notes rather than in this paragraph. For a customer confirmed to have no release pipeline use: `Code changes are reviewed through a Pull Request and merged into the agreed branch for the Main code solution. Changes are prepared in DEV and deployed using Dataverse solutions.` This is the user-defined standard, not evidence that a specific deployment occurred. Describe a verified pipeline in the introduction for customers with a release pipeline. Do not classify an unknown pipeline as absent.

In the following sections, explain the actual deployment process: solution export/import, package type and, where applicable, the pipeline used after source extraction. These are customer-specific facts, not default steps. Include the approved main-solution backup method when confirmed.

Use the user-approved guide layout without copying another customer's values or errors. For every customer, include the process summary table before Deployment steps. Keep the two-column layout and include only verified facts; use `To be confirmed` for unknown values. This table is the stable handoff for another engineer, not a deployment log.

#### N.1 Deployment approach

| Topic | Deployment information |
|---|---|
| Deployment method | Always include separate `Dataverse Solution` and `Code changes` descriptions. Name the Dataverse delivery solution and code solution separately; explain the manual managed-package option and customer-feedback gate when applicable; describe PR/branch and the verified build/release route or component preparation in DEV when no deployment pipeline is used. Mark tools and unverified procedures as standard guidance, not observed facts. |
| Repository | Include the verified customer repository link and the actual PR target branch, if known. |
| Environments | List every verified customer environment and its clickable URL, one per line (for example `DEV: https://.../`). Include Microsoft 365 or other deployment targets when applicable. Omit environments the customer does not use; never invent URLs. |
| Azure DevOps | Link the customer's Azure DevOps Pipelines page, with spaces URL-encoded. |
| Release Pipelines | Name the verified release or pipeline and its actual purpose; distinguish infrastructure, build and solution deployment. |
| Solution | Identify separately the `Code solution` and `Dataverse solution`. Attribute stakeholder-supplied names and identify missing Visual Studio checks. If the customer names `Default Solution` as a reference, describe it as discovery-only, not an exportable delivery container; include the actual named delivery solution or `[Dataverse deployment solution to be confirmed]`. Use `[Main code solution to be confirmed]` when the code name is not established. Do not treat the PR target branch, the code `.sln` and the Dataverse solution as interchangeable. |
| DEV -> UAT | State the verified route. Manual Dataverse: increase the version, export as managed from DEV and import to UAT for customer testing. Release definition: name the artifact and actual stages; state manual advancement and approvals only when verified. Build pipeline without release: explain what happens after a PR is merged and whether the pipeline builds, publishes or deploys. If there is no UAT, say so, omit UAT import/testing, and describe the verified PROD route separately; do not infer a PROD deployment just because PROD exists. If the solution is DEV-only, state that explicitly. |
| UAT -> PROD | Describe the verified route. Where UAT does not exist, explicitly state `DEV -> PROD (no UAT)` and describe that route instead. |
| Manual deployment | Before changes, use the customer-approved backup process with confirmed coverage for Default Solution components and the selected named solution; record the backup reference and do not claim the system Default Solution can be exported. Then increase the appropriate confirmed named solution or approved implementation solution version, export that named solution as managed from DEV, and import it into the approved verified destination, such as PROD after required testing, customer feedback and approval. The environment-backup method, coverage and recovery remain to be confirmed if not evidenced. This is standard guidance, not proof of a historical backup or deployment. For projects verified to have no pipeline, also describe applicable manual component builds, registration, packaging and validation, without inventing tooling or prescribing duplicate target registration. |
| Dependencies | To be confirmed |
| Work-item tracking | To be confirmed |
| Important notes | To be confirmed |

In `Azure DevOps`, provide the customer project pipeline navigation link. In `Release Pipelines`, identify the verified release definition or pipeline, its actual purpose and any material limitation. Distinguish release creation from stage execution and configured triggers from observed run reasons. An infrastructure pipeline is not automatically a Dataverse deployment pipeline. Keep both rows before the environment transitions.

Meaning of three rows (confirmed by the user):
- `Dependencies`: what is delivered outside the IDE and outside the exported Dataverse solution, so that another engineer must handle it separately. Examples: plugin steps (an assembly does not bring its steps), custom APIs, environment variables, connection references, flows to reactivate, data to migrate, web apps outside Dataverse (for example a training website), and import order or prerequisite solutions. Separate what is inside the solution from what is outside it.
- `Work-item tracking`: where each change and deployment is recorded. Include the verified tracking-system and project link when available, plus links to the specific work items used in the chapter. Do not invent an organization, project or URL; describe access limitations or the agreed alternative when tracking cannot be verified.
- `Important notes`: always include all five mandatory notes from `SKILL.md`: approved main-solution backup and work-item reference; never use the `Default Solution` as the deployment package; a merged PR or successful pipeline run does not prove deployment to PROD; for plugin changes verify registered steps and images separately; and confirm the purpose of any additional Dataverse environment before including it in a deployment route. Add material customer-specific warnings as appropriate. These generic cautions do not assert that a plugin, additional environment, backup or deployment exists. Put all notes in this row, not below Deployment steps. Not a work log.

For `Release Pipelines`, distinguish definitions from individual runs and build pipelines from deployment pipelines. State stages, triggers, package types and artifacts only when verified. A green stage indicator alone does not prove which solution version is installed. If both code releases and manual Dataverse imports exist, describe each concisely in the applicable rows.

For PR-based code changes without a deployment pipeline, explicitly say the PR merges source but does not deploy it. Describe the manual path from merged source to DEV components, the named solution, managed package and verified destination(s), including tools, tests and approvals. Assess Plugin Registration Tool for relevant plugin registrations or updates, the Microsoft Plugin Registration Tool for Custom API registration, and SQL 4 CDS for applicable data or metadata checks, distinguishing customer-verified use from standard examples. Never present SQL 4 CDS as the plugin deployment tool; data writes need separate authorization. Mark a release or pipeline not used only when verified. A merge, build or missing pipeline is not proof of deployment. Follow the dedicated `PR with manual deployment and no deployment pipeline` section and variant C in `SKILL.md`.

#### N.2 Deployment steps

In every customer chapter and chat draft, use the mandatory step 1 from `SKILL.md` on identifying affected components in the named Dataverse solution, and the applicable step 2 backup wording. For a customer without a release pipeline, identify the code solution and Dataverse delivery solution separately in the approach table and steps, with placeholders if needed; preserve correct existing hard-coded `Main` references. Never export the system `Default Solution`. For releases, state that environment backup tasks are enabled only when verified; otherwise request verification or report the observed disabled/absent state. Always include separate step 3 from `SKILL.md`: for code changes prepare a GitHub branch and complete an approved PR linked to the relevant Azure DevOps work item, with both `fix/{PBI}` and `feature/{PBI}` bullets. Use `/`, never a backslash. Link using the customer's approved method and report access limitations or conflicts rather than inventing a link. The PR is merged into the agreed target branch; delete only the source branch when no longer needed and permitted by customer policy, after checking whether GitHub deleted it automatically. Treat the PR step as conditional for solution-only deployments and identify any verified repository or branch-policy conflict without inventing a PR or GitHub use. The overview itself remains read-only.

Always write these steps in English, translating source instructions from Portuguese or another language without changing their meaning. Use the applicable standard variant in SKILL.md: A for a build artifact plus release definition; B for an Azure DevOps pipeline without a separate release definition; C for manual Dataverse deployment after a PR merge; D for manual deployment without a PR. Number steps consecutively and adapt to environments that actually exist. Put important notes only in the first Deployment approach table, not below the steps. Include how the PR merge reaches the solution build/deployment when applicable. Fill names and behavior only from customer evidence. Record deployment and test details in the work item. If a user-confirmed procedure conflicts with configured triggers or observed release reasons, label the discrepancy and preserve it for confirmation.

For projects verified to have no pipeline, describe the manual component/tooling process in the first table's `Manual deployment` row and applicable steps; put material cautions in the first table's `Important notes` row. Assess builds, packaging, registrations, configuration, external deployment order and validation, including plugin steps and Custom API registrations where relevant. Include actual tools and components only when verified; otherwise describe a check or an unresolved detail, not an asserted customer fact. Do not prescribe duplicate manual builds or registrations when a verified pipeline or solution import already handles them.

#### N.3 Solutions Overview in UAT

When UAT exists, use this English intro immediately before the table: "The table below lists the most recent solutions already deployed to UAT that are awaiting validation before deployment to Production. It also shows their versions and types, and the references, which list, whenever possible, the PBI, the Feedback item, the case and, where applicable, the Pull Request." If verified evidence shows that the latest build already reached PROD, say in the 9 pt note under the table that nothing is pending validation. When the customer has no UAT, including by explicit stakeholder confirmation, use the heading `N.3 Solutions Overview — DEV / PROD (no UAT)` and a truthful introduction to the observed environments instead; never assert UAT validation in that case. Keep actual deployment dates and status evidence-based, and state the agreed customer-feedback gate before PROD in the approach table.

| Solution Name | Version and Type | Current environment | Deployed on | Publisher | Reference |
|---|---|---|---|---|---|
| To be confirmed | To be confirmed | To be confirmed | To be confirmed | To be confirmed | To be confirmed |

List useful recent solutions. Distinguish source versions and recorded imports from current installation, identify the deployment person and their evidenced role in Reference when known, and link PRs only where the solution relationship is supported. Do not add columns for pipeline or deployed-by details.

Cell conventions (same in every chapter):

- `Version and Type`: installed version and type on separate lines (`1.0.0.3` / `Unmanaged`); for repository solutions add `Source: x.y.z.w` and `Both configured` when the build packages both types, then a `UAT: version, type` line only when read from the environment.
- `Current environment`: `UAT` only when verified in the environment (state the date in a note); otherwise `Not installed in UAT` when verified absent, or the verification gap.
- `Deployed on`: `DD/MM/YYYY` plus a short evidence phrase (`import`, `release 18, build 900`, `last modified in UAT; no import recorded in the solution history`). Never use `~` or month-only dates once the solution history or release record is available.
- `Reference`: `PBI: n; Feedback: n` (PBI first; add Feature, Bug, Task or Epic only when verified), each linked through the verified tracking-system URL; add PR links where the PR changed that solution; write `Deployed by <person>` or `Release requested by <person>` here (no extra column); `(title match)` for an inferred link; `None found` after a stated title search.
- One short note under the table gives the verification date and sources.

#### N.4 Recent Pull Requests

Intro sentence (mandatory, in English, immediately before the table). Choose by the verified deployment route of the customer:

- When releases are used: "This table lists the most recent pull requests, with their title and status: Open, or Merged and Deployed, followed by the environment where the change was deployed. It also shows the work items (the PBI, the Feedback and/or the Case) and the affected solution, where applicable."
- When there are no releases: "This table lists the most recent pull requests, with their title and status: Open, Merged, or Manually deployed where applicable, followed by the environment where the change was deployed. It also shows the work items (the PBI, the Feedback and/or the Case) and the affected solution, where applicable."

| Pull Request | Title | Status | Author | Work item | Solution(s) affected |
|---|---|---|---|---|---|
| To be confirmed | To be confirmed | To be confirmed | To be confirmed | To be confirmed | To be confirmed |

Use the customer's actual chapter number for N and always make this the fourth subsection. Link the PR number and include its target branch (`#128 → main`). Include open and merged PRs in the same table, with explicit status (`Still open`, `Merged on DD/MM/YYYY`, `Closed without merge on DD/MM/YYYY`), the actual title and the author account or verified display name (keep an existing `Name (login)` form). Investigate work-item links and solution relationships until no cell is unknown (see `references/research.md`, "Evidence methods that avoid `To be confirmed`"); do not invent facts. In `Work item` show verified items as `PBI: n; Feedback: n` and write `None linked in the PR` when a complete check shows none. In `Solution(s) affected` give the solution names, or `None (plugin assembly code only)`. In the PR table never write `To be confirmed`: name the solution from the changed files, write `None found` when nothing is found after a complete check, and `N/A` when it does not apply (for example a web app outside Dataverse). Reserve `To be confirmed` for non-PR cells that cannot be reached with the available access, and say why in a note. Do not copy example rows from another customer's repository. A PR merge is not a deployment. Show current UAT work items separately in subsections N.1–N.3 when relevant.

User-mandated rules for both tables (from the Copilot prompt the user wants respected; they take precedence over older wording above where they differ):

- Use only data verified from GitHub, Azure DevOps (work items, builds, releases) and the Dataverse environments. Never invent data. If a fact genuinely cannot be verified after the methods in `references/research.md`, write `To be confirmed` (and, for PR-table cells, prefer the resolved values `None found` / `N/A` defined above); if nothing exists, write `None found`.
- Dates are `dd/mm/yyyy`. Keep technical names verbatim (solution unique/display names, PBI, PR, UAT, PROD, Azure DevOps).
- Work item and PR references are links (`PBI: 12345; Feedback: 67890; PR #12`).
- Under each table add a short note in 9 pt with the source of the data and the date it was checked.
- Solutions table: `Solution Name` as shown in the environment; `Version and Type` = version on line 1 and `Managed`/`Unmanaged` on line 2, read from the UAT solution list and solution history (if only the repository was checked, prefix `Source:` and say the installed version and type were not verified); `Current environment` = where it is currently installed (UAT or PROD); `Deployed on` = date with brief context (`import of 1.0.0.3`), exactly `Not deployed` when never deployed; `Publisher`; `Reference` = PBI, Feedback, Feature and PR links, or `None found`.
- PR table: `Pull Request` link formatted `#<number> → <target branch>` (keep the arrow already used in the guide); `Status` always shows the PR state and its deployment, on separate lines: `Open` (nothing else), or `Merged on dd/mm/yyyy` followed by `Deployed to: UAT (dd/mm/yyyy)` / `Deployed to: UAT (dd/mm/yyyy), PROD (dd/mm/yyyy)` when releases deploy the change, or `Manually deployed to: UAT (dd/mm/yyyy)` when the customer has no releases and the solution was imported manually (import and publish), or `Not deployed` when it reached no environment (name the environment it still misses, for example `Not deployed to PROD`). Always name the environment(s) where it was deployed. To decide, compare the merge date with the deployment history of the affected solution(s) (UAT solution history; PROD only if checked, otherwise say so in the note and never claim PROD). `Open` replaces `Still open`; use `Closed without merge on dd/mm/yyyy` for abandoned PRs. `Work item` = linked PBI/Feedback/Feature/Case as links (`PBI: n; Feedback: n; Case: CAS-n`; the case number only when found in a verified work-item title or PR text), or `None linked in the PR`. `Solution(s) affected` = the solutions containing the changed components.
- Order PR rows from newest to oldest.
- Do not change any other section of the document.

#### Exceptions / Important Notes (within N.1–N.3)

Include only customer-specific exceptions that materially affect deployment.

## Azure DevOps Deployment Template

Use the separate "Azure-DevOps-Deployment-Template.md" for the individual deployment record.
