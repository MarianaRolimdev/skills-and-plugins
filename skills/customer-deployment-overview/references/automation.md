# Generation and safe update

All paths below are examples. Resolve scripts and templates relative to this skill directory; use absolute paths and an existing, user-approved output directory. Prerequisites: Python 3.10+ for validation and artifact generation; Windows, PowerShell 5.1+ and locally installed Word for direct Word updates. Excel is not required to generate the workbook.

Before using any helper that opens Word, ask the user to save and close all Word sessions and avoid opening another until the helper finishes. The helpers refuse to start while a Word process is already running; they never stop existing processes. If an unrelated Word session starts during automation, the helper leaves the application running rather than closing its documents.

## Output contract

- One central Word guide: ask the user to select the exact existing guide and approved output location. If no guide exists, initialise `Customer-Deployment-Guide.docx` only when explicitly requested and the destination is approved. Never create a second guide merely because its filename differs and never initialise over an existing file.
- One Excel evidence inventory can cover one or many customers in a generation run. The writer creates a new workbook only; it refuses to overwrite an existing workbook. If an inventory already exists, preserve it and agree on a new output path or a separately approved reconciliation process. Do not silently destroy manually entered evidence.
- Generate the reusable `Azure-DevOps-Deployment-Template.md`; the Word guide may reference it. An existing byte-identical template is reused without modification. If it differs, preserve it and agree a reconciliation or new path rather than overwrite it.
- Keep customer-specific deployment dates, run IDs, individual versions and tests in the Azure DevOps work item. Do not automatically post or edit work items.

## Workflow

1. Research and classify findings using `research.md`; construct one input per customer using `evidence-contract.md`. Validate each with `python "<skill>/scripts/build_artifacts.py" validate --input "<customer.json>"`.
2. Generate a draft when requested or when Word cannot safely be updated: `python "<skill>/scripts/build_artifacts.py" chat --input "<customer.json>"`. Reconcile its legacy layout with the approved four-subsection guide before presenting the complete chapter, including its introduction and every table row.
3. When requested, generate the evidence workbook and reusable template. Multiple `--input` arguments create one inventory containing multiple customers:

   `python "<skill>/scripts/build_artifacts.py" support --input "<customer-a.json>" --input "<customer-b.json>" --excel "<new-inventory.xlsx>" --template "<new-template.md>"`

   The workbook must not already exist; an existing identical template is reused. The workbook contains the detailed evidence and the UAT checklist. Review output for sensitive data before sharing.
3. Read the exact user-selected guide and its current heading levels, table contents and manual text; calculate its SHA-256 hash for the reviewed snapshot. Before changing an existing guide, create and verify an independent backup at a new user-approved path outside the guide directory. The merge and legacy helpers delete their temporary swap backups; those are not retained backups. When similarly named files exist, confirm the selected full path instead of assuming an older nomination. If the file does not yet exist and its parent is approved, use `scripts/deployment-overview.ps1 -Action Initialize -DocumentPath "<guide.docx>"`. Initialisation refuses an existing document and creates Purpose, How to use, Customer chapters and a deployment-template reference. Treat equivalent existing purpose/how-to sections as such; do not silently delete or rewrite them to change their labels.
4. Prepare the Word merge input in an approved temporary directory:

   `python "<skill>/scripts/build_artifacts.py" word-input --input "<customer.json>" --document-hash "<64-character-reviewed-SHA256>" --output "<new-temporary-merge.json>"`

   The current renderer emits legacy seven-column PR and solution tables, may add a pipeline column and does not guarantee N.1–N.4. Do not insert or present its output unchanged as compliant. Prepare and review a merge input matching the approved guide layout: N.1 approach table, N.2 numbered steps, N.3 six-column solutions table and N.4 `Pull Request | Title | Status | Author | Work item | Solution(s) affected`, with open and merged PRs explicitly labelled. Investigate missing links rather than padding rows with unknown PBI or Feedback labels. Import dates and deployment people require appropriate evidence; a PR reference establishes no deployment. If the existing chapter needs moving, renumbering or replacing unsupported tables, the merge helper cannot safely do so; preserve the original and request manual reconciliation rather than silently appending or renumbering.

   Read the existing heading styles, customer content and table cells. Set the customer heading level and parent to match the guide; for an existing row change supply exact `expected_old` cells and obtain a decision on conflicts. The helper does not delete obsolete rows or entire narratives. Re-read and re-hash after any reconciliation.
5. Immediately before the write, obtain the user's confirmation that the document is closed and nobody else is editing it. Invoke:

   `& "<skill>/scripts/merge-customer-guide.ps1" -DocumentPath "<guide.docx>" -InputPath "<temporary-merge.json>"`

   The helper checks common secret patterns, owner files, local exclusive access, the researched hash, unique heading placement and exact old values. It edits a temporary copy and replaces only after a second hash check. User confirmation remains necessary because no local check fully detects remote coauthoring or closes the last replacement race. Never delete a stale owner file, terminate the user's Word instance, bypass a check or initialise over an existing document. If anything is ambiguous, locked, missing or unsupported, stop, preserve the original and report the blocker.
6. If the existing guide lacks an `Azure DevOps Deployment Template` appendix or reference, add a short reference using the same merge helper: set `customer` to `Azure DevOps Deployment Template`, `customer_heading_level` to `1`, and `overview.paragraphs` to a single sentence naming the generated template. Use a freshly reviewed hash, a research date and an internal source. The helper inserts future level-1 customer chapters before that appendix. Preserve a pre-existing appendix; use only exact, approved replacements if required. Do not add a duplicate or overwrite user content.
7. Reopen read-only or inspect the package and verify the existing content, customer section, tables, hyperlinks and table of contents. Report exactly which outputs were created/updated and the coverage and unknowns. If Word times out or the outcome is unknown, stop and inspect the original hash, locks and helper process; do not blindly retry, delete owner files or terminate another person's Word. Provide the lookup in chat until the operation can be safely reconciled.

The established `deployment-overview.ps1` and `merge-customer-guide.ps1` remain available for legacy anchored and unanchored guides. Neither deletes obsolete rows or replaces an entire manually authored section; a long existing narrative or combined lookup cannot be silently removed just to achieve the new style. Agree separately on any cleanup. When a document has conflicting or unsupported table columns, preserve it and stop for reconciliation.

## Configure links for surgical Word editing

The surgical helper has no default organization, repository or target branch. Supply verified HTTPS templates and repository mappings explicitly; the example values below are fictitious:

```python
import guide_edit as guide

document = guide.GuideDoc("<approved-copy.docx>")
guide.set_repos({"project": "example/project"})
links = guide.Links(
    document.parts["word/_rels/document.xml.rels"].decode("utf-8"),
    work_item_url_template="https://dev.azure.com/example/_workitems/edit/{number}",
    pull_request_url_template="https://github.com/{repository}/pull/{number}",
)
```

Replace the example organization and repository with verified values. Use `{wi:123}` for a work-item link, `{pr:project:5}` for a PR link, and `{prl:project:5:develop}` only when `develop` is the verified target branch. The helper rejects missing templates, unsafe template URLs and missing PR target branches rather than guessing.

## Surgical fill of an existing guide

Use this route only when the user explicitly asks to fill placeholders or bring existing chapters to the approved layout in place. It complements the merge helper, which cannot restructure tables.

1. Copy the selected guide to a temporary directory and hash the original: that is the reviewed hash. Never edit the live file.
2. List the body children with `python "<skill>/scripts/guide_edit.py" outline "<copy.docx>"` and the cells of a table with `python "<skill>/scripts/guide_edit.py" table "<copy.docx>" <child-index>`.
3. Write a throwaway build script outside the skill that imports `guide_edit` (`GuideDoc`, `Links`, `deployment_table`, `rewrite_paragraph`, `new_paragraph_like`, `replace_t`, `set_repos`). Configure links as described above. Map only the target children to replacements and save `edited_A.docx`; untouched children, including user-protected chapters, stay byte-identical. Use the approved table headers; keep `Current environment` at least 1600 and `Publisher` at least 1250 dxa so header words do not break; select widths that fit the actual guide.
4. Refresh the table of contents on a copy: `powershell -NoProfile -File "<skill>/scripts/word-refresh-toc-render.ps1" -InDoc "<A copy>" -OutDoc "<new-B.docx>" -PageDir "<new-or-empty-dir>"`. The output and log must not already exist. It uses hidden Word automation, writes a heading/page log and renders pages to JPEG. It never force-terminates Word processes and may leave an automation instance running when ownership is uncertain.
5. Validate: the package opens in Word; a text dump diff of original versus B shows only the intended changes (the table of contents aside); protected chapters are identical; every new hyperlink resolves; inspect the rendered pages (header row repeats, no mid-word breaks in headers, rows do not split).
6. Ask the user to confirm that the guide is closed and not coauthored, then run `powershell -NoProfile -File "<skill>/scripts/replace-guide-safely.ps1" -Target "<guide>" -NewFile "<B.docx>" -ExpectedHash "<reviewed hash>" -BackupPath "<outside the guide folder>" -ConfirmedClosed`. It aborts on a changed hash, a Word owner file or a lock, keeps the backup and verifies the final hash.
7. Re-open the final file read-only and report what changed, every correction (old → new, evidence), unresolved facts and access limits, and the backup path. Remove temporary Word processes you started; never touch others'.

## Validation

Run `python -B "<skill>/tests/test_build_artifacts.py"`, `python -B "<skill>/tests/test_guide_edit.py"` (surgical helpers and the safe-replace script, temporary files only), and the applicable PowerShell tests under `tests/`. Verify discovery using the target runtime's documented method. Word and Excel COM tests use temporary files only; `merge-customer-guide-test.ps1` accepts a sample document but copies it before editing. Ensure the original hash is unchanged. Excel formula-like strings are written as text. No scanner can detect every possible secret: prohibit secret collection and review generated artifacts before release.
