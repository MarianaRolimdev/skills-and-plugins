import importlib.util
import json
import subprocess
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path
from xml.etree import ElementTree


ROOT = Path(__file__).resolve().parents[1]
SCRIPT = ROOT / "scripts" / "build_artifacts.py"
sys.dont_write_bytecode = True
spec = importlib.util.spec_from_file_location("deployment_artifacts", SCRIPT)
module = importlib.util.module_from_spec(spec)
spec.loader.exec_module(module)


def fixture(name):
    return json.loads((ROOT / "examples" / name).read_text(encoding="utf-8"))


def section(entry, name):
    return next(x for x in entry["sections"] if x["heading"] == name)


class DeploymentArtifactTests(unittest.TestCase):
    def test_complete_skill_files_and_lookup_templates_are_present(self):
        required = (
            "SKILL.md", "references/research.md", "references/evidence-contract.md", "references/automation.md",
            "templates/word-guide-outline.md", "templates/azure-devops-deployment-template.md",
            "scripts/build_artifacts.py", "scripts/assert-safe-input.ps1", "scripts/merge-customer-guide.ps1",
            "scripts/deployment-overview.ps1", "examples/expected-lookup.md",
        )
        for path in required:
            self.assertTrue((ROOT / path).is_file(), path)
        instructions = (ROOT / "SKILL.md").read_text(encoding="utf-8")
        self.assertIn("Before updating a Word guide, obtain explicit permission", instructions)
        self.assertIn("closed and nobody else is editing or coauthoring it", instructions)
        self.assertIn("no default customer, organization, repository, environment, document, publisher or tracking system", instructions)
        self.assertIn("Topic | Deployment information", instructions)
        self.assertIn("write deployment steps in English", instructions)
        self.assertIn("A PR merge is not a deployment", instructions)
        self.assertIn("legacy layout", instructions)
        self.assertIn("do not invent pipeline evidence", instructions)
        self.assertNotIn("N.3 Recent Pull Requests", instructions)
        outline = (ROOT / "templates" / "word-guide-outline.md").read_text(encoding="utf-8")
        self.assertIn("| Solution Name | Version and Type | Current environment | Deployed on | Publisher | Reference |", outline)
        self.assertNotIn("Deployed by |", outline)
        self.assertIn("| Pull Request | Title | Status | Author | Work item | Solution(s) affected |", outline)
        research = (ROOT / "references/research.md").read_text(encoding="utf-8")
        self.assertIn("verify both the release definition's artifact triggers and the actual release/run reason", research)
        self.assertIn("user's specified window", research)

    def test_package_has_no_fixed_customer_or_private_paths(self):
        forbidden = (
            b"C:" + b"\\Users\\",
            b"dev.azure.com/" + b"Net" + b"IT",
            b"github.com/" + b"Ali" + b"star-CE",
            b"Ni" + b"ko",
            b"Maria" + b"na.Rolim",
        )
        for path in ROOT.rglob("*"):
            if not path.is_file() or path.suffix.lower() not in {".md", ".py", ".ps1", ".json"}:
                continue
            data = path.read_bytes().lower()
            for value in forbidden:
                with self.subTest(path=path.relative_to(ROOT), forbidden=value):
                    self.assertNotIn(value.lower(), data)

    def test_single_solution_manual_lookup_is_short_and_correct(self):
        data = module.validate(fixture("manual-customer.json"))
        word = module.prepare_word(data, "a" * 64)
        self.assertTrue(word["enforce_compact_lookup"])
        self.assertEqual([s["heading"] for s in word["sections"]], ["Solutions overview", "Recent PRs"])
        self.assertIn("Manual Dataverse solution export and import", word["overview"]["paragraphs"][0])
        self.assertIn("Export from DEV and import into UAT", word["overview"]["paragraphs"][0])
        rows = section(word, "Solutions overview")["tables"][0]["rows"]
        self.assertEqual(len(rows), 1)
        self.assertTrue(rows[0]["cells"][0].startswith("Example Main"))

    def test_customer_steps_are_numbered_ordered_and_evidence_backed(self):
        raw = fixture("manual-customer.json")
        raw["facts"].append({"id": "backup", "classification": "A", "confidence": "Confirmed", "statement": "Back up the main solution before changing it using the approved process.", "evidence": [{"type": "user", "source": "Illustrative approved process"}]})
        raw["steps"] = ["backup", "uat_path"]
        data = module.validate(raw)
        word = module.prepare_word(data, "a" * 64)
        self.assertEqual([s["heading"] for s in word["sections"]], ["Deployment steps", "Solutions overview", "Recent PRs"])
        self.assertEqual(section(word, "Deployment steps")["paragraphs"], [
            "1. Back up the main solution before changing it using the approved process.",
            "2. Export from DEV and import into UAT",
        ])
        self.assertNotIn("pipeline release", module.render_chat(data).lower())
        raw = fixture("pipeline-customer.json")
        raw["steps"] = ["deployment_detail"]
        with self.assertRaisesRegex(module.ValidationError, "cannot be placed"):
            module.validate(raw)
        raw = fixture("manual-customer.json")
        raw["steps"] = ["manual", "manual"]
        with self.assertRaisesRegex(module.ValidationError, "distinct"):
            module.validate(raw)

    def test_multiple_solutions_and_applicable_pipeline(self):
        data = module.validate(fixture("pipeline-customer.json"))
        word = module.prepare_word(data, "b" * 64)
        self.assertIn("Example release pipeline", word["overview"]["paragraphs"][0])
        self.assertEqual([s["heading"] for s in word["sections"][:3]], ["Deployment approach", "Solutions overview", "Recent PRs"])
        approach = section(word, "Deployment approach")["tables"][0]
        self.assertEqual(approach["headers"], ["Topic", "Deployment information"])
        self.assertEqual([r["cells"][0] for r in approach["rows"]], list(module.DEPLOYMENT_APPROACH_TOPICS))
        self.assertIn("Example project > Pipelines > Releases", approach["rows"][3]["cells"][1])
        self.assertIn("DEV, UAT and PROD", approach["rows"][5]["cells"][1])
        self.assertEqual(approach["rows"][8]["cells"][1], "To be confirmed")
        matrix = section(word, "Solutions overview")["tables"][0]
        headers = list(module.GUIDE_SOLUTION_COLUMNS)
        headers.insert(-1, "Azure DevOps pipeline")
        self.assertEqual(matrix["headers"], headers)
        self.assertEqual([r["cells"][0] for r in matrix["rows"]], ["Example Core", "Example Extra"])
        self.assertIn("Managed in UAT and PROD", matrix["rows"][0]["cells"][1])
        self.assertIn("Example Azure DevOps release pipeline", matrix["rows"][0]["cells"][6])
        self.assertEqual(matrix["rows"][1]["cells"][6], "To be confirmed")
        self.assertIn("#8", matrix["rows"][0]["cells"][7])
        self.assertIn("PBI: 123", matrix["rows"][0]["cells"][7])
        self.assertIn("Feedback: 456", matrix["rows"][0]["cells"][7])
        pr = section(word, "Recent PRs")["tables"][0]["rows"][0]["cells"]
        self.assertIn("PBI: 123", pr[4])
        self.assertIn("Feedback: 456", pr[4])
        self.assertEqual("Merged", pr[2])
        self.assertEqual("18/11/2026", pr[3])
        self.assertEqual(pr[1], "Add event form validation")
        self.assertEqual(pr[5], "Example Core")
        self.assertEqual(pr[6], "Example Author")
        self.assertIn("#8 → main", pr[0])
        self.assertEqual(section(word, "Work items in validation")["tables"][0]["rows"][0]["cells"][4], "External Testing (work item)")
        self.assertEqual(word["customer_parent_heading"], "Customer chapters")

    def test_pipeline_column_requires_customer_use_and_specific_mapping(self):
        manual = module.prepare_word(module.validate(fixture("manual-customer.json")), "a" * 64)
        self.assertNotIn("Azure DevOps pipeline", section(manual, "Solutions overview")["tables"][0]["headers"])

        raw = fixture("pipeline-customer.json")
        raw.pop("azure_devops_pipeline_facts")
        with self.assertRaisesRegex(module.ValidationError, "only for customers with confirmed"):
            module.validate(raw)
        raw = fixture("pipeline-customer.json")
        raw["azure_devops_pipeline_facts"] = ["core_name"]
        with self.assertRaisesRegex(module.ValidationError, "requires confirmed pipeline"):
            module.validate(raw)
        raw = fixture("pipeline-customer.json")
        raw["solutions"][0]["fields"]["Azure DevOps pipeline"] = ["core_name"]
        with self.assertRaisesRegex(module.ValidationError, "requires pipeline or stakeholder"):
            module.validate(raw)
        raw = fixture("pipeline-customer.json")
        raw.pop("azure_devops_pipeline_facts")
        with self.assertRaisesRegex(module.ValidationError, "only for customers with confirmed"):
            module.validate(raw)

    def test_solution_lookup_labels_reported_environment_without_inferring_other_presence(self):
        raw = fixture("pipeline-customer.json")
        raw["facts"].append({"id": "reported_uat", "classification": "A", "confidence": "Confirmed", "statement": "Present", "evidence": [{"type": "user", "source": "Customer report", "deployment_evidence": "stakeholder_report", "environment": "ACC", "environment_role": "UAT", "observed_on": "2026-11-20", "solution": "Example Core"}]})
        raw["solutions"][0]["fields"]["UAT"] = ["reported_uat"]
        row = section(module.prepare_word(module.validate(raw), "a" * 64), "Solutions overview")["tables"][0]["rows"][0]
        self.assertIn("UAT: Reported: Present", row["cells"][2])
        self.assertNotIn("DEV:", row["cells"][2])
        self.assertNotIn("PROD:", row["cells"][2])
        self.assertEqual(row["cells"][3], "To be confirmed")

    def test_import_date_requires_exact_import_evidence(self):
        raw = fixture("pipeline-customer.json")
        raw["facts"].append({"id": "import_uat", "classification": "A", "confidence": "Confirmed", "statement": "Imported", "evidence": [{"type": "pipeline", "source": "Import result", "deployment_evidence": "successful_import", "environment": "ACC", "environment_role": "UAT", "observed_on": "2026-11-20", "solution": "Example Core", "version": "2.0", "solution_type": "Managed", "deployed_by": "Example Person", "deployed_by_role": "release requested for"}]})
        raw["facts"].append({"id": "source_version", "classification": "A", "confidence": "Confirmed", "statement": "1.5", "evidence": [{"type": "repository", "source": "Solution manifest", "repository": "example/project", "file": "Solution.xml", "lines": "1-5"}]})
        raw["facts"].append({"id": "publisher", "classification": "A", "confidence": "Confirmed", "statement": "example (repository)", "evidence": [{"type": "repository", "source": "Solution manifest", "repository": "example/project", "file": "Solution.xml", "lines": "1-5"}]})
        raw["solutions"][0]["fields"]["UAT"] = ["import_uat"]
        raw["solutions"][0]["fields"]["Source version"] = ["source_version"]
        raw["solutions"][0]["fields"]["Publisher"] = ["publisher"]
        row = section(module.prepare_word(module.validate(raw), "a" * 64), "Solutions overview")["tables"][0]["rows"][0]["cells"]
        self.assertIn("UAT: 20/11/2026", row[3])
        self.assertIn("UAT: 2.0 (Managed)", row[1])
        self.assertIn("Repository: 1.5", row[1])
        self.assertEqual(row[2], "To be confirmed")
        self.assertEqual(row[4], "example (repository)")
        self.assertEqual(row[5], "UAT: Example Person (release requested for)")
        raw.pop("_facts_by_id")
        raw["facts"][-3]["evidence"][0]["deployment_evidence"] = "environment_observation"
        with self.assertRaisesRegex(module.ValidationError, "requires successful import"):
            module.validate(raw)

    def test_unknowns_are_never_guessed(self):
        data = module.validate(fixture("manual-customer.json"))
        word = module.prepare_word(data, "a" * 64)
        cells = section(word, "Solutions overview")["tables"][0]["rows"][0]["cells"]
        self.assertEqual(cells[2:6], ["To be confirmed"] * 4)
        self.assertIn("PBI: To be confirmed", cells[6])
        self.assertIn("Feedback: To be confirmed", cells[6])
        self.assertIn("To be confirmed", section(word, "Recent PRs")["paragraphs"][0])

    def test_deployment_and_technical_evidence_cannot_enter_lookup(self):
        raw = fixture("pipeline-customer.json")
        raw["lookup"]["Important notes"] = ["deployment_detail"]
        with self.assertRaisesRegex(module.ValidationError, "cannot be placed"):
            module.validate(raw)
        for field in ("overview", "exceptions"):
            raw = fixture("pipeline-customer.json")
            raw[field] = ["deployment_detail"]
            with self.subTest(field=field), self.assertRaisesRegex(module.ValidationError, "cannot be placed"):
                module.validate(raw)
        raw = fixture("pipeline-customer.json")
        raw["solutions"][0]["fields"]["Notes"] = ["uat_presence"]
        with self.assertRaisesRegex(module.ValidationError, "cannot be placed"):
            module.validate(raw)
        data = module.validate(fixture("pipeline-customer.json"))
        word = json.dumps(module.prepare_word(data, "a" * 64))
        self.assertNotIn("run 194", word)
        rows = module.workbook_rows([data])["Facts and Evidence"]
        self.assertTrue(any("run 194" in str(row) for row in rows))
        self.assertNotIn("run 194", module.deployment_template())

    def test_confirmed_facts_require_evidence_and_repository_lineage(self):
        raw = fixture("manual-customer.json")
        raw["facts"][1]["evidence"][0].pop("lines")
        with self.assertRaisesRegex(module.ValidationError, "repository, file and lines"):
            module.validate(raw)
        raw = fixture("manual-customer.json")
        raw["facts"][0]["evidence"] = []
        with self.assertRaisesRegex(module.ValidationError, "require evidence"):
            module.validate(raw)
        data = module.validate(fixture("manual-customer.json"))
        rows = module.workbook_rows([data])["Facts and Evidence"]
        self.assertTrue(any("CRM/Solutions/Main/Solution.xml" in row for row in rows))
        self.assertTrue(any("4-12" in row for row in rows))

    def test_uat_checklist_is_complete_and_source_alone_is_not_validation(self):
        raw = fixture("manual-customer.json")
        data = module.validate(raw)
        rows = module.workbook_rows([data])["UAT Checklist"]
        self.assertEqual(len(rows) - 1, len(module.UAT_CATEGORIES))
        self.assertTrue(all(row[3] == "To be confirmed" for row in rows[1:]))
        raw = fixture("manual-customer.json")
        raw["uat_checks"] = [{"category": "Solution presence", "status": "Verified", "fact_ids": ["core"]}]
        with self.assertRaisesRegex(module.ValidationError, "category-appropriate deployment evidence"):
            module.validate(raw)
        verified = module.validate(fixture("pipeline-customer.json"))
        rows = module.workbook_rows([verified])["UAT Checklist"]
        self.assertEqual(next(r for r in rows if r[1:3] == ["Example Core", "Solution presence"])[3], "Verified")
        extra = [row for row in rows[1:] if row[1] == "Example Extra"]
        self.assertEqual(len(extra), len(module.UAT_CATEGORIES))
        self.assertTrue(all(row[3] == "To be confirmed" for row in extra))

    def test_uat_verification_requires_scoped_and_appropriate_evidence(self):
        raw = fixture("pipeline-customer.json")
        raw["uat_checks"][0].pop("scope")
        with self.assertRaisesRegex(module.ValidationError, "explicit scope"):
            module.validate(raw)

        raw = fixture("pipeline-customer.json")
        raw["facts"][8]["evidence"][0]["deployment_evidence"] = "functional_validation"
        with self.assertRaisesRegex(module.ValidationError, "category-appropriate"):
            module.validate(raw)

        raw = fixture("pipeline-customer.json")
        raw["facts"][8]["evidence"][0]["observed_on"] = "2026-11-21"
        with self.assertRaisesRegex(module.ValidationError, "cannot postdate"):
            module.validate(raw)

        raw = fixture("pipeline-customer.json")
        raw["facts"][8]["evidence"][0]["environment_role"] = "PROD"
        with self.assertRaisesRegex(module.ValidationError, "category-appropriate"):
            module.validate(raw)

        raw = fixture("pipeline-customer.json")
        raw["uat_checks"][0]["scope"] = "Example Extra"
        with self.assertRaisesRegex(module.ValidationError, "category-appropriate"):
            module.validate(raw)

        raw = fixture("pipeline-customer.json")
        raw["uat_checks"][0]["scope"] = "Customer-wide"
        with self.assertRaisesRegex(module.ValidationError, "scoped to one solution"):
            module.validate(raw)

        raw = fixture("pipeline-customer.json")
        raw["uat_checks"][0]["scope"] = "A solution not in the matrix"
        with self.assertRaisesRegex(module.ValidationError, "must match a solution"):
            module.validate(raw)

        raw = fixture("pipeline-customer.json")
        raw["uat_checks"][0]["category"] = "Solution version"
        with self.assertRaisesRegex(module.ValidationError, "category-appropriate"):
            module.validate(raw)
        raw["facts"][8]["evidence"][0]["version"] = "1.0.0.0"
        module.validate(raw)

        raw = fixture("pipeline-customer.json")
        raw["uat_checks"][0]["category"] = "Managed/Unmanaged"
        with self.assertRaisesRegex(module.ValidationError, "category-appropriate"):
            module.validate(raw)
        raw["facts"][8]["evidence"][0]["solution_type"] = "Managed"
        module.validate(raw)

        raw = fixture("pipeline-customer.json")
        raw["facts"][8]["evidence"][0]["deployment_evidence"] = ["environment_observation"]
        with self.assertRaisesRegex(module.ValidationError, "Invalid deployment evidence"):
            module.validate(raw)

        raw = fixture("pipeline-customer.json")
        raw["facts"][8]["evidence"] = [{"type": "pipeline", "source": "Run succeeded"}]
        with self.assertRaisesRegex(module.ValidationError, "category-appropriate"):
            module.validate(raw)

        raw["facts"][8]["evidence"] = [{"type": "pipeline", "source": "Successful import", "deployment_evidence": "successful_import", "environment": "ACC", "environment_role": "UAT", "observed_on": "2026-11-20", "solution": "Example Core", "version": "1.0.0.0"}]
        module.validate(raw)
        raw = fixture("pipeline-customer.json")
        raw["facts"][8]["evidence"] = [{"type": "pipeline", "source": "Successful import", "deployment_evidence": "successful_import", "environment": "ACC", "environment_role": "UAT", "observed_on": "2026-11-20", "solution": "Example Core", "version": "1.0.0.0"}]
        raw["uat_checks"][0]["category"] = "Plugins"
        with self.assertRaisesRegex(module.ValidationError, "category-appropriate"):
            module.validate(raw)

    def test_solution_environment_cannot_be_confirmed_from_source_files(self):
        raw = fixture("manual-customer.json")
        raw["facts"].append({"id": "uat", "classification": "A", "confidence": "Confirmed", "statement": "Installed in UAT", "evidence": [{"type": "repository", "source": "Solution manifest", "repository": "example/repo", "file": "Solution.xml", "lines": "1-5"}]})
        raw["solutions"][0]["fields"]["UAT"] = ["uat"]
        with self.assertRaisesRegex(module.ValidationError, "confirmed solution environment"):
            module.validate(raw)

        raw["facts"][-1]["evidence"] = [{"type": "user", "source": "Customer reported the solution in UAT", "deployment_evidence": "stakeholder_report", "environment": "ACC", "environment_role": "UAT", "observed_on": "2026-11-20", "solution": "Example Main"}]
        data = module.validate(raw)
        cells = module.workbook_rows([data])["Solutions"][1]
        self.assertEqual(cells[6], "Reported: Installed in UAT")

        raw = fixture("manual-customer.json")
        raw["facts"].append({"id": "uat", "classification": "C", "confidence": "Confirmed", "statement": "Customer reports UAT", "evidence": [{"type": "user", "source": "Customer report", "deployment_evidence": "stakeholder_report", "environment": "ACC", "environment_role": "UAT", "observed_on": "2026-11-20", "solution": "Example Main"}]})
        raw["uat_checks"] = [{"category": "Solution presence", "status": "Verified", "fact_ids": ["uat"]}]
        with self.assertRaisesRegex(module.ValidationError, "category-appropriate"):
            module.validate(raw)

    def test_concise_cells_and_strict_heading_type(self):
        raw = fixture("manual-customer.json")
        raw["facts"][0]["statement"] = "x" * 301
        with self.assertRaisesRegex(module.ValidationError, "concise limit"):
            module.prepare_word(module.validate(raw), "a" * 64)
        raw = fixture("manual-customer.json")
        raw["customer_heading_level"] = True
        with self.assertRaisesRegex(module.ValidationError, "heading_level"):
            module.validate(raw)

    def test_conflicts_and_inferences_are_explicit(self):
        raw = fixture("manual-customer.json")
        raw["facts"][0]["confidence"] = "Inferred"
        raw["facts"][3]["confidence"] = "Conflict found"
        raw["overview"] = ["manual", "pipeline_gap"]
        data = module.validate(raw)
        word = module.prepare_word(data, "a" * 64)
        self.assertIn("Inferred:", word["overview"]["paragraphs"][0])
        self.assertIn("Conflict found — To be confirmed", word["overview"]["paragraphs"][0])

    def test_complete_copy_ready_chat_and_evidenced_references(self):
        data = module.validate(fixture("pipeline-customer.json"))
        content = module.render_chat(data)
        for expected in ("Example Pipeline Customer", "Example release pipeline", "Event form change", "PBI: 123", "Feedback: 456", "Example Author", "Example Core", "Example Extra", "#8", "18/11/2026", "External Testing (work item)", "https://github.com/example/pipeline-customer/pull/8"):
            self.assertIn(expected, content)
        self.assertNotIn("run 194", content)
        result = subprocess.run([sys.executable, str(SCRIPT), "chat", "--input", str(ROOT / "examples" / "pipeline-customer.json")], capture_output=True, text=True, encoding="utf-8")
        self.assertEqual(result.returncode, 0, result.stderr)
        self.assertIn("Event form change", result.stdout)
        self.assertIn("https://github.com/example/pipeline-customer/pull/8", result.stdout)

    def test_unconfirmed_solution_relationship_and_open_pr_are_not_invented(self):
        raw = fixture("pipeline-customer.json")
        link = raw["recent_changes"][0]["solutions"][0]
        link["relationship"] = "To be confirmed"
        link.pop("evidence_fact")
        pr = raw["recent_changes"][0]["pull_requests"][0]
        pr["state"] = "Open"
        pr.pop("merged_on")
        content = module.render_chat(module.validate(raw))
        self.assertIn("Example Core (relationship To be confirmed)", content)
        self.assertIn("Open", content)
        self.assertIn("#8 → main", content)
        self.assertNotIn("18/11/2026", content)
        raw = fixture("pipeline-customer.json")
        raw["recent_changes"][0]["solutions"][0].pop("evidence_fact")
        with self.assertRaises(module.ValidationError):
            module.validate(raw)

    def test_same_pr_across_changes_has_one_row_and_no_unconfirmed_solution_link(self):
        raw = fixture("pipeline-customer.json")
        original = raw["recent_changes"][0]
        original["solutions"][0]["relationship"] = "To be confirmed"
        original["solutions"][0].pop("evidence_fact")
        raw["recent_changes"].append({"change": "Follow-up", "evidence_fact": "pr_example", "pull_requests": [dict(original["pull_requests"][0])]})
        word = module.prepare_word(module.validate(raw), "a" * 64)
        rows = section(word, "Recent PRs")["tables"][0]["rows"]
        self.assertEqual(len(rows), 1)
        self.assertEqual(rows[0]["cells"][0].count("#8"), 1)
        self.assertNotIn("#8", section(word, "Solutions overview")["tables"][0]["rows"][0]["cells"][7])

    def test_recent_pr_without_work_item_or_solution_remains_visible(self):
        raw = fixture("pipeline-customer.json")
        raw["facts"].append({"id": "pr9", "classification": "B", "confidence": "Confirmed", "statement": "PR 9 details", "evidence": [{"type": "pull_request", "source": "Illustrative GitHub PR 9"}]})
        raw["recent_changes"].append({
            "change": "Contact form update", "evidence_fact": "pr9",
            "pull_requests": [{"number": 9, "title": "Update contact form", "author": "Another Author", "url": "https://github.com/example/pipeline-customer/pull/9", "state": "Merged", "target_branch": "main", "merged_on": "2026-11-19", "evidence_fact": "pr9"}]
        })
        data = module.validate(raw)
        rows = section(module.prepare_word(data, "a" * 64), "Recent PRs")["tables"][0]["rows"]
        row = next(item["cells"] for item in rows if item["cells"][0].endswith("/9"))
        self.assertEqual(row[1], "Update contact form")
        self.assertIn("PBI: To be confirmed", row[4])
        self.assertIn("Feedback: To be confirmed", row[4])
        self.assertEqual(row[5], "To be confirmed")
        self.assertEqual(row[6], "Another Author")
        workbook = module.workbook_rows([data])["Recent changes"]
        self.assertTrue(any("Update contact form" in item[5] for item in workbook[1:]))

    def test_missing_pr_metadata_is_not_guessed(self):
        raw = fixture("pipeline-customer.json")
        pr = raw["recent_changes"][0]["pull_requests"][0]
        pr.pop("title")
        pr.pop("author")
        pr.pop("merged_on")
        data = module.validate(raw)
        content = module.render_chat(data)
        cells = section(module.prepare_word(data, "a" * 64), "Recent PRs")["tables"][0]["rows"][0]["cells"]
        self.assertEqual(cells[1], "To be confirmed")
        self.assertEqual(cells[6], "To be confirmed")
        self.assertEqual(cells[3], "To be confirmed")
        self.assertEqual(cells[2], "Merged")

    def test_pbi_feedback_and_each_pr_author_are_explicit(self):
        raw = fixture("pipeline-customer.json")
        change = raw["recent_changes"][0]
        change["pull_requests"].append({"number": 9, "title": "Follow-up", "author": "automation-bot[bot]", "url": "https://github.com/example/pipeline-customer/pull/9", "state": "Open", "evidence_fact": "pr_example"})
        data = module.validate(raw)
        rows = section(module.prepare_word(data, "a" * 64), "Recent PRs")["tables"][0]["rows"]
        cells = rows[0]["cells"]
        self.assertIn("PBI: 123", cells[4])
        self.assertIn("Feedback: 456", cells[4])
        self.assertEqual(cells[6], "Example Author")
        self.assertEqual(rows[1]["cells"][2], "Open")
        self.assertEqual(rows[1]["cells"][3], "To be confirmed")
        self.assertEqual(rows[1]["cells"][6], "automation-bot[bot]")
        workbook = module.workbook_rows([data])["Recent changes"][1]
        self.assertIn("feedback_example", workbook[-1])
        self.assertIn("Feedback: 456", workbook[3])

        raw = fixture("pipeline-customer.json")
        raw["recent_changes"][0]["work_items"].append(dict(raw["recent_changes"][0]["work_item"]))
        with self.assertRaisesRegex(module.ValidationError, "Duplicate work item"):
            module.validate(raw)

        raw = fixture("pipeline-customer.json")
        raw["recent_changes"][0]["work_items"][0]["evidence_fact"] = "pr_example"
        with self.assertRaisesRegex(module.ValidationError, "Work item requires confirmed evidence"):
            module.validate(raw)

    def test_unknown_work_item_type_is_not_guessed_as_pbi_or_feedback(self):
        raw = fixture("pipeline-customer.json")
        change = raw["recent_changes"][0]
        change.pop("work_items")
        change["work_item"]["type"] = "To be confirmed"
        change["work_item"]["evidence_fact"] = "pr_example"
        cells = section(module.prepare_word(module.validate(raw), "a" * 64), "Recent PRs")["tables"][0]["rows"][0]["cells"]
        self.assertIn("123 (type To be confirmed)", cells[4])

    def test_pr_display_name_and_title_reference_are_explicit(self):
        raw = fixture("pipeline-customer.json")
        change = raw["recent_changes"][0]
        change["work_item"]["reference_note"] = "referenced in title"
        change["pull_requests"][0]["author"] = "example-login"
        change["pull_requests"][0]["author_display_name"] = "Example Author"
        data = module.validate(raw)
        cells = section(module.prepare_word(data, "a" * 64), "Recent PRs")["tables"][0]["rows"][0]["cells"]
        self.assertEqual(cells[6], "Example Author — example-login")
        self.assertIn("PBI: 123 (referenced in title)", cells[4])
        self.assertIn("[#8 → main](https://github.com/example/pipeline-customer/pull/8)", module.render_chat(data))
        raw = fixture("pipeline-customer.json")
        raw["recent_changes"][0]["pull_requests"][0]["author_display_name"] = "Example Author"
        del raw["recent_changes"][0]["pull_requests"][0]["author"]
        with self.assertRaisesRegex(module.ValidationError, "display name requires"):
            module.validate(raw)

    def test_secret_patterns_fail_without_echoing_values(self):
        tokens = ["ghp_" + "A" * 36, "password=" + "hunter2example", "https://user:pass@example.invalid", "https://example.invalid/?sig=" + "secretvalue", "-----BEGIN PRIVATE KEY-----", "Bearer " + "syntheticcredential123", "AuthType=OAuth;Url=https://example.invalid", "connectionString=" + "synthetic-value"]
        for token in tokens:
            with self.subTest(kind=token[:4]):
                raw = fixture("manual-customer.json")
                raw["facts"][0]["statement"] = token
                with self.assertRaises(module.ValidationError) as caught:
                    module.validate(raw)
                self.assertNotIn(token, str(caught.exception))
        with self.assertRaises(module.ValidationError):
            module.reject_secrets({"client_secret": "not-a-real-secret"})
        with self.assertRaises(module.ValidationError):
            module.reject_secrets({"token": "synthetic-value"})
        with self.assertRaises(module.ValidationError):
            module.make_xlsx({"Unsafe": [["password=" + "synthetic-value"]]})
        module.reject_secrets({"client_secret": "[redacted]"})
        module.reject_secrets("Connection References: verify the connection after import.")

    def test_xlsx_is_structural_xml_and_treats_formulas_as_text(self):
        raw = fixture("manual-customer.json")
        raw["facts"][0]["statement"] = "=1+1"
        data = module.validate(raw)
        other = module.validate(fixture("pipeline-customer.json"))
        content = module.make_xlsx(module.workbook_rows([data, other]))
        import io
        with zipfile.ZipFile(io.BytesIO(content)) as z:
            for name in z.namelist():
                if name.endswith(".xml") or name.endswith(".rels"):
                    ElementTree.fromstring(z.read(name))
            summary = z.read("xl/worksheets/sheet1.xml").decode()
            details = z.read("xl/worksheets/sheet2.xml").decode()
            self.assertIn("Example Manual Customer", summary)
            self.assertIn("Example Pipeline Customer", summary)
            self.assertIn("=1+1", details)
            self.assertNotIn("<f>", details)
            self.assertIn('t="inlineStr"', details)

    def test_deployment_template_contains_every_required_field(self):
        template = module.deployment_template()
        for name in module.DEPLOYMENT_FIELDS:
            self.assertIn("| " + name + " |", template)

    def test_command_outputs_do_not_overwrite_and_reject_secrets(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            bad = fixture("manual-customer.json")
            bad["facts"][0]["statement"] = "client_secret=" + "example-value"
            source = root / "input.json"
            source.write_text(json.dumps(bad), encoding="utf-8")
            excel = root / "evidence.xlsx"
            template = root / "template.md"
            command = [sys.executable, str(SCRIPT), "support", "--input", str(source), "--excel", str(excel), "--template", str(template)]
            result = subprocess.run(command, capture_output=True, text=True)
            self.assertNotEqual(result.returncode, 0)
            self.assertNotIn("example-value", result.stderr + result.stdout)
            self.assertFalse(excel.exists())
            self.assertFalse(template.exists())
            source.write_text(json.dumps(fixture("manual-customer.json")), encoding="utf-8")
            result = subprocess.run(command, capture_output=True, text=True)
            self.assertEqual(result.returncode, 0, result.stderr)
            before = excel.read_bytes()
            template_before = template.read_bytes()
            second_excel = root / "second.xlsx"
            second_command = [sys.executable, str(SCRIPT), "support", "--input", str(source), "--excel", str(second_excel), "--template", str(template)]
            result = subprocess.run(second_command, capture_output=True, text=True)
            self.assertEqual(result.returncode, 0, result.stderr)
            self.assertEqual(template.read_bytes(), template_before)
            result = subprocess.run(command, capture_output=True, text=True)
            self.assertNotEqual(result.returncode, 0)
            self.assertEqual(excel.read_bytes(), before)
            template.write_text("A manually edited template", encoding="utf-8")
            third_excel = root / "third.xlsx"
            third_command = [sys.executable, str(SCRIPT), "support", "--input", str(source), "--excel", str(third_excel), "--template", str(template)]
            result = subprocess.run(third_command, capture_output=True, text=True)
            self.assertNotEqual(result.returncode, 0)
            self.assertFalse(third_excel.exists())
            self.assertEqual(template.read_text(encoding="utf-8"), "A manually edited template")

    def test_merge_input_is_secret_checked_even_without_canonical_schema(self):
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "merge.json"
            path.write_text(json.dumps({"customer": "Example", "password": "synthetic-secret"}), encoding="utf-8")
            result = subprocess.run([sys.executable, str(SCRIPT), "check-secrets", "--input", str(path)], capture_output=True, text=True)
            self.assertNotEqual(result.returncode, 0)
            self.assertNotIn("synthetic-secret", result.stderr + result.stdout)


if __name__ == "__main__":
    unittest.main(verbosity=2)
