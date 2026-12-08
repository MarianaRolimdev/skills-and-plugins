"""Render a compact lookup, evidence workbook and deployment template without network access."""

from __future__ import annotations

import argparse
import io
import json
import re
import sys
import zipfile
from datetime import date
from pathlib import Path
from xml.sax.saxutils import escape, quoteattr


TOPICS = (
    "Repository", "Deployment method", "Environments", "DEV -> UAT", "UAT -> PROD",
    "Pipeline/workflow", "Solution strategy", "Connection References", "Environment Variables",
    "Dependencies", "Important notes",
)
DEPLOYMENT_APPROACH_TOPICS = (
    "Deployment method", "Repository", "Environments", "Azure DevOps releases", "Solution",
    "DEV -> UAT", "UAT -> PROD", "Pipeline", "Manual deployment", "Dependencies",
    "Work-item tracking", "Important notes",
)
SOLUTION_COLUMNS = ("Solution", "Purpose", "Deployment method", "Managed/Unmanaged", "DEV", "UAT", "PROD", "Notes")
REFERENCE_COLUMNS = ("Change / Work item", "PBI", "Feedback", "Solution", "PR", "PR author", "UAT / work-item status")
GUIDE_SOLUTION_COLUMNS = ("Solution Name", "Version and Type", "Current environment", "Deployed on", "Publisher", "Deployed by", "Reference")
GUIDE_PIPELINE_COLUMN = "Azure DevOps pipeline"
GUIDE_PR_COLUMNS = ("Pull Request", "Change", "Status", "Merged on", "Work Item", "Solution", "Author")
GUIDE_UAT_COLUMNS = ("Change / Work item", "PBI", "Feedback", "Solution", "UAT / work-item status")
UAT_CATEGORIES = (
    "Solution presence", "Solution version", "Managed/Unmanaged", "Plugins", "Cloud Flows",
    "Connection References", "Environment Variables", "Workflows", "Relevant applications/components",
    "Customer-specific exceptions",
)
DEPLOYMENT_FIELDS = (
    "Customer", "Case / Work item", "Change", "Repository", "Pull Request", "Solution", "Solution version",
    "Source environment", "Target environment", "Deployment method", "Pipeline/workflow", "Pipeline run",
    "Components", "Dependencies", "Manual steps", "Validation", "Result", "Deployment date", "Deployed by",
    "Notes / issues",
)
CONFIDENCE = {"Confirmed", "Inferred", "To be confirmed", "Conflict found"}
CLASSIFICATIONS = {"A", "B", "C", "D"}
SOURCES = {"repository", "pull_request", "pipeline", "solution_export", "work_item", "environment", "user", "other"}
UAT_STATUS = {"To be confirmed", "Verified", "Failed", "Not applicable", "Conflict found"}
DEPLOYMENT_EVIDENCE = {
    "environment_observation": {"environment", "work_item"},
    "successful_import": {"pipeline", "work_item", "environment"},
    "functional_validation": {"environment", "work_item"},
    "stakeholder_report": {"user"},
}
SOLUTION_CHECKS = {"Solution presence", "Solution version", "Managed/Unmanaged"}
UNKNOWN = "To be confirmed"


class ValidationError(ValueError):
    pass


# Defence in depth only: never ingest actual credentials, even if a detector misses them.
SECRET_PATTERNS = (
    re.compile(r"-----BEGIN (?:RSA |EC |OPENSSH |DSA |ENCRYPTED )?PRIVATE KEY-----", re.I),
    re.compile(r"\b(?:gh[pousr]_[A-Za-z0-9_]{20,}|github_pat_[A-Za-z0-9_]{20,})\b"),
    re.compile(r"\bAKIA[0-9A-Z]{16}\b"),
    re.compile(r"\beyJ[A-Za-z0-9_-]{8,}\.[A-Za-z0-9_-]{8,}\.[A-Za-z0-9_-]{8,}\b"),
    re.compile(r"(?i)\bBearer\s+(?!\[?redacted\]?|<redacted>)[A-Za-z0-9._~+/-]{12,}"),
    re.compile(r"(?i)https?://[^\s/:@]+:[^\s/@]+@"),
    re.compile(r"(?i)[?&](?:sig|signature|token|access_token|code|client_secret)=[^&\s]+"),
    re.compile(r"(?i)\bAuthType\s*=\s*[^;\s]+\s*;\s*(?:Url|Server|ServiceUri)\s*="),
    re.compile(r"(?i)\b(?:connection[_ -]?string|database[_ -]?url)\b[\"']?\s*[:=]\s*[\"']?(?!\[?redacted\]?|<redacted>|to be confirmed|n/a|\*+)[^\s\"'\]},;]+"),
    re.compile(r"(?i)\b(?:password|passwd|pwd|client[_ -]?secret|account[_ -]?key|sharedaccesskey|sharedaccesssignature|access[_ -]?token|refresh[_ -]?token|api[_ -]?key|authorization)\b[\"']?\s*[:=]\s*[\"']?(?!\[?redacted\]?|<redacted>|to be confirmed|n/a|\*+)[^\s\"'\]},;]+"),
)
SECRET_KEY = re.compile(r"(?i)^(?:password|passwd|pwd|client[_ -]?secret|account[_ -]?key|sharedaccesskey|sharedaccesssignature|(?:access|refresh|id|bearer|personal[_ -]?access)[_ -]?token|token|pat|api[_ -]?key|authorization|connection[_ -]?string|private[_ -]?key)$")
REDACTED = {"", "[redacted]", "<redacted>", "redacted", "to be confirmed", "n/a", "***"}
CONTROL = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\ud800-\udfff\ufffe\uffff]")
ID = re.compile(r"^[a-z0-9][a-z0-9_-]{0,79}$")


def reject_secrets(value: object) -> None:
    if isinstance(value, dict):
        for key, item in value.items():
            if SECRET_KEY.fullmatch(str(key).strip()) and str(item).strip().lower() not in REDACTED:
                raise ValidationError("Potential sensitive field detected; remove it before generating outputs.")
            reject_secrets(str(key))
            reject_secrets(item)
    elif isinstance(value, list):
        for item in value:
            reject_secrets(item)
    elif isinstance(value, str):
        if CONTROL.search(value) or any(p.search(value) for p in SECRET_PATTERNS):
            raise ValidationError("Potential secret or unsupported control character detected; remove it before generating outputs.")


def require(condition: bool, message: str) -> None:
    if not condition:
        raise ValidationError(message)


def text(value: object, label: str, *, maximum: int = 4000) -> str:
    require(isinstance(value, str) and 0 < len(value.strip()) <= maximum, f"Invalid {label}.")
    return value.strip()


def only_keys(obj: object, permitted: set[str], label: str) -> dict:
    require(isinstance(obj, dict), f"{label} must be an object.")
    require(not (set(obj) - permitted), f"Unexpected field in {label}.")
    return obj


def iso_date(value: object, label: str) -> date:
    try:
        require(isinstance(value, str), f"Invalid {label}.")
        parsed = date.fromisoformat(value)
        require(parsed.isoformat() == value, f"Invalid {label}.")
        return parsed
    except ValueError as exc:
        raise ValidationError(f"Invalid {label}.") from exc


def environment_evidence(fact: dict, role: str, solution: str) -> list[dict]:
    return [item for item in fact.get("evidence", []) if item.get("deployment_evidence") in {
        "environment_observation", "successful_import", "stakeholder_report"
    } and item.get("environment_role") == role and isinstance(item.get("solution"), str)
        and item["solution"].casefold() == solution.casefold()]


def supports_uat(item: dict, category: str, status: str, scope: str) -> bool:
    if item.get("environment_role") != "UAT":
        return False
    if category in SOLUTION_CHECKS:
        solution = item.get("solution")
        if not isinstance(solution, str) or not solution.strip():
            return False
        if scope.casefold() != "customer-wide" and solution.casefold() != scope.casefold():
            return False
        if status != "Not applicable" and category == "Solution version" and not item.get("version"):
            return False
        if status != "Not applicable" and category == "Managed/Unmanaged" and item.get("solution_type") not in {"Managed", "Unmanaged"}:
            return False
    kind = item.get("deployment_evidence")
    if status == "Not applicable":
        return kind in {"environment_observation", "stakeholder_report"}
    if kind == "environment_observation":
        return True
    if kind == "successful_import":
        return status == "Verified" and category in SOLUTION_CHECKS
    return kind == "functional_validation" and category not in SOLUTION_CHECKS


def change_work_items(change: dict) -> list[dict]:
    items = change.get("work_items", [])
    require(isinstance(items, list), "work_items must be an array.")
    legacy = change.get("work_item")
    return ([legacy] if legacy is not None else []) + items


def validate(data: object) -> dict:
    reject_secrets(data)
    data = only_keys(data, {"customer", "researched_on", "activity_status", "customer_heading_level", "customer_parent_heading", "facts", "lookup", "deployment_approach", "solutions", "exceptions", "overview", "steps", "uat_checks", "recent_changes", "azure_devops_pipeline_facts"}, "input")
    customer = text(data.get("customer"), "customer", maximum=120)
    require("\n" not in customer and "\r" not in customer, "Customer must be a single paragraph.")
    require(type(data.get("customer_heading_level")) is int and data["customer_heading_level"] in (1, 2), "customer_heading_level must be 1 or 2.")
    if "customer_parent_heading" in data:
        text(data["customer_parent_heading"], "customer_parent_heading", maximum=120)
    require(data.get("activity_status") in ("Confirmed active", "Unconfirmed"), "Invalid activity_status.")
    researched_on = iso_date(data.get("researched_on"), "researched_on")
    require(isinstance(data.get("facts"), list), "facts must be an array.")
    facts = {}
    for fact in data["facts"]:
        only_keys(fact, {"id", "classification", "confidence", "statement", "evidence"}, "fact")
        key = text(fact.get("id"), "fact id", maximum=80)
        require(bool(ID.fullmatch(key)) and key not in facts, "Invalid or duplicate fact id.")
        require(fact.get("classification") in CLASSIFICATIONS, "Invalid fact classification.")
        require(fact.get("confidence") in CONFIDENCE, "Invalid confidence.")
        text(fact.get("statement"), "fact statement")
        require(fact["classification"] != "D" or fact["confidence"] in {"To be confirmed", "Conflict found"}, "Open questions must have unresolved confidence.")
        evidence = fact.get("evidence", [])
        require(isinstance(evidence, list), "evidence must be an array.")
        require(fact["confidence"] != "Confirmed" or bool(evidence), "Confirmed facts require evidence.")
        for item in evidence:
            only_keys(item, {"type", "source", "repository", "file", "lines", "workflow", "solution_export", "deployment_evidence", "environment", "environment_role", "observed_on", "solution", "version", "solution_type", "deployed_by", "deployed_by_role"}, "evidence")
            require(item.get("type") in SOURCES, "Invalid evidence type.")
            text(item.get("source"), "evidence source")
            for field in ("repository", "file", "lines", "workflow", "solution_export", "environment", "solution", "version", "deployed_by", "deployed_by_role"):
                if field in item:
                    text(item[field], "evidence field")
            if "deployed_by" in item or "deployed_by_role" in item:
                require(item.get("deployment_evidence") == "successful_import" and "deployed_by" in item,
                        "A deployment person requires successful import evidence.")
            if item["type"] == "repository":
                require(all(isinstance(item.get(k), str) and item[k].strip() for k in ("repository", "file", "lines")), "Repository evidence requires repository, file and lines.")
            if "solution_type" in item:
                require(isinstance(item["solution_type"], str) and item["solution_type"] in {"Managed", "Unmanaged"}, "Invalid observed solution type.")
            kind = item.get("deployment_evidence")
            if kind is not None:
                require(isinstance(kind, str) and kind in DEPLOYMENT_EVIDENCE and item["type"] in DEPLOYMENT_EVIDENCE[kind], "Invalid deployment evidence type or source.")
                text(item.get("environment"), "evidence environment", maximum=120)
                require(isinstance(item.get("environment_role"), str) and item["environment_role"] in {"DEV", "UAT", "PROD"}, "Deployment evidence needs the environment_role DEV, UAT or PROD.")
                require(iso_date(item.get("observed_on"), "evidence observed_on") <= researched_on, "Evidence observation cannot postdate research.")
                if kind == "successful_import":
                    text(item.get("solution"), "imported solution", maximum=200)
                    text(item.get("version"), "imported solution version", maximum=120)
        facts[key] = fact

    def check_refs(refs: object, *, guide: bool) -> None:
        require(isinstance(refs, list), "Fact references must be an array.")
        for ref in refs:
            require(isinstance(ref, str) and ref in facts, "Unknown fact reference.")
            if guide:
                require(facts[ref]["classification"] in {"A", "D"}, "Per-deployment or evidence-only facts cannot be placed in the customer lookup.")

    lookup = data.get("lookup", {})
    require(isinstance(lookup, dict) and not (set(lookup) - set(TOPICS)), "Invalid lookup topic.")
    for refs in lookup.values():
        check_refs(refs, guide=True)
    pipeline_refs = data.get("azure_devops_pipeline_facts", [])
    check_refs(pipeline_refs, guide=True)
    for ref in pipeline_refs:
        fact = facts[ref]
        require(fact["confidence"] == "Confirmed" and any(item["type"] in {"pipeline", "user"} for item in fact["evidence"]),
                "Azure DevOps pipeline use requires confirmed pipeline or stakeholder evidence.")
    deployment_approach = data.get("deployment_approach", {})
    require(isinstance(deployment_approach, dict) and not (set(deployment_approach) - set(DEPLOYMENT_APPROACH_TOPICS)), "Invalid deployment approach topic.")
    if deployment_approach:
        require(bool(pipeline_refs), "The deployment approach table is only for customers with confirmed Azure DevOps pipeline use.")
        for refs in deployment_approach.values():
            check_refs(refs, guide=True)
    solutions = data.get("solutions", [])
    require(isinstance(solutions, list), "solutions must be an array.")
    seen_names = set()
    for solution in solutions:
        only_keys(solution, {"name_fact", "fields"}, "solution")
        name_ref = solution.get("name_fact")
        check_refs([name_ref], guide=True)
        solution_name = render_fact(facts[name_ref])
        name_key = solution_name.casefold()
        require(name_key not in seen_names, "Duplicate solution name.")
        seen_names.add(name_key)
        fields = solution.get("fields", {})
        require(isinstance(fields, dict) and not (set(fields) - (set(SOLUTION_COLUMNS[1:]) | {"Source version", "Publisher", "Azure DevOps pipeline"})), "Invalid solution field.")
        for refs in fields.values():
            check_refs(refs, guide=True)
        if fields.get("Azure DevOps pipeline"):
            require(bool(pipeline_refs), "A solution pipeline requires confirmed customer Azure DevOps pipeline use.")
            for ref in fields["Azure DevOps pipeline"]:
                fact = facts[ref]
                if fact["confidence"] == "Confirmed":
                    require(any(item["type"] in {"pipeline", "user"} for item in fact["evidence"]),
                            "A confirmed solution pipeline requires pipeline or stakeholder evidence.")
        for env in ("DEV", "UAT", "PROD"):
            for ref in fields.get(env, []):
                if facts[ref]["confidence"] == "Confirmed":
                    require(bool(environment_evidence(facts[ref], env, solution_name)), "A confirmed solution environment needs matching solution and environment evidence: a dated observation, successful import or explicitly labelled stakeholder report.")
    for key in ("overview", "exceptions"):
        refs = data.get(key, [])
        check_refs(refs, guide=True)
        require(len(refs) <= 3, f"Too many {key} entries for a concise guide.")
    steps = data.get("steps", [])
    check_refs(steps, guide=True)
    require(len(steps) <= 12 and len(steps) == len(set(steps)), "Steps must contain at most twelve distinct fact references.")
    for ref in steps:
        statement = render_fact(facts[ref])
        require(len(statement) <= 300 and "\n" not in statement and "\r" not in statement, "Deployment steps must be single lines of at most 300 characters.")

    def confirmed_sources(ref: object, allowed: set[str], label: str) -> set[str]:
        check_refs([ref], guide=False)
        fact = facts[ref]
        sources = {item["type"] for item in fact.get("evidence", [])}
        require(fact["confidence"] == "Confirmed" and bool(sources & allowed), f"{label} requires confirmed evidence.")
        return sources

    def short(value: object, label: str, maximum: int) -> str:
        result = text(value, label, maximum=maximum)
        require("\n" not in result and "\r" not in result, f"{label} must be a single line.")
        return result

    def url(value: object, label: str) -> None:
        result = short(value, label, 500)
        require(bool(re.fullmatch(r"https://[^\s/]+(?:/[^\s]*)?", result, re.I)), f"Invalid {label}.")

    recent = data.get("recent_changes", [])
    require(isinstance(recent, list), "recent_changes must be an array.")
    reference_keys = set()
    solution_refs = {item["name_fact"] for item in solutions}
    for change in recent:
        only_keys(change, {"change", "evidence_fact", "work_item", "work_items", "solutions", "pull_requests", "uat"}, "recent change")
        description = short(change.get("change"), "change description", 120)
        confirmed_sources(change.get("evidence_fact"), {"work_item", "pull_request", "repository", "user"}, "Change")
        key = description.casefold()
        seen_items = set()
        for work_item in change_work_items(change):
            only_keys(work_item, {"type", "number", "url", "evidence_fact", "reference_note"}, "work item reference")
            item_type = short(work_item.get("type"), "work item type", 40)
            raw_number = work_item.get("number")
            require(isinstance(raw_number, (str, int)) and not isinstance(raw_number, bool), "Invalid work item number.")
            number = str(raw_number)
            require(bool(re.fullmatch(r"[A-Za-z0-9-]{1,40}", number)), "Invalid work item number.")
            item_key = (item_type.casefold(), number.casefold())
            require(item_key not in seen_items, "Duplicate work item reference.")
            seen_items.add(item_key)
            if "url" in work_item:
                url(work_item["url"], "work item URL")
            if "reference_note" in work_item:
                short(work_item["reference_note"], "work item reference note", 160)
            allowed = {"work_item", "user"}
            if item_type == UNKNOWN:
                allowed.add("pull_request")
            confirmed_sources(work_item.get("evidence_fact"), allowed, "Work item")
            key += "|" + item_type.casefold() + "|" + number.casefold()
        require(key not in reference_keys, "Duplicate change/work-item reference.")
        reference_keys.add(key)
        linked = change.get("solutions", [])
        require(isinstance(linked, list), "Change solutions must be an array.")
        seen_links = set()
        for link in linked:
            only_keys(link, {"name_fact", "relationship", "evidence_fact"}, "solution link")
            name_ref = link.get("name_fact")
            require(isinstance(name_ref, str) and name_ref in solution_refs and name_ref not in seen_links, "A solution link must reference a unique listed solution.")
            seen_links.add(name_ref)
            relationship = link.get("relationship")
            require(relationship in {"Confirmed", "To be confirmed", "Conflict found"}, "Invalid solution relationship.")
            if relationship == "Confirmed":
                sources = confirmed_sources(link.get("evidence_fact"), {"work_item", "user", "environment", "pull_request", "repository"}, "Solution relationship")
                require(bool(sources & {"work_item", "user", "environment"}) or {"pull_request", "repository"}.issubset(sources), "A confirmed solution relationship needs direct evidence or both PR and solution evidence.")
        prs = change.get("pull_requests", [])
        require(isinstance(prs, list), "Pull requests must be an array.")
        seen_prs = set()
        for pr in prs:
            only_keys(pr, {"number", "title", "author", "author_display_name", "url", "state", "target_branch", "merged_on", "evidence_fact"}, "pull request reference")
            number = str(pr.get("number", ""))
            require(bool(re.fullmatch(r"[0-9]{1,12}", number)) and number not in seen_prs, "Invalid or duplicate PR number.")
            seen_prs.add(number)
            url(pr.get("url"), "pull request URL")
            require(pr.get("state") in {"Merged", "Open", "Closed (unmerged)"}, "Invalid pull request state.")
            if "title" in pr:
                short(pr["title"], "pull request title", 256)
            if "author" in pr:
                short(pr["author"], "pull request author", 120)
            if "author_display_name" in pr:
                short(pr["author_display_name"], "pull request author display name", 120)
                require("author" in pr, "A display name requires the actual PR author account.")
            if "target_branch" in pr:
                short(pr["target_branch"], "target branch", 80)
            if "merged_on" in pr:
                require(pr["state"] == "Merged" and iso_date(pr["merged_on"], "PR merged_on") <= researched_on, "Only already-merged PRs may have a merge date.")
            confirmed_sources(pr.get("evidence_fact"), {"pull_request"}, "Pull request")
        uat = change.get("uat")
        if uat is not None:
            only_keys(uat, {"status", "basis", "evidence_fact"}, "UAT work-item status")
            short(uat.get("status"), "UAT work-item status", 80)
            require(uat.get("basis") in {"work_item", "reported"}, "UAT status must identify whether it is a work-item state or a report.")
            allowed = {"work_item"} if uat["basis"] == "work_item" else {"work_item", "user"}
            confirmed_sources(uat.get("evidence_fact"), allowed, "UAT status")
    checks = data.get("uat_checks", [])
    require(isinstance(checks, list), "uat_checks must be an array.")
    seen_categories = set()
    for check in checks:
        only_keys(check, {"category", "status", "fact_ids", "notes", "scope"}, "UAT check")
        category = check.get("category")
        require(category in UAT_CATEGORIES, "Invalid UAT category.")
        if "scope" in check:
            scope = text(check["scope"], "UAT scope", maximum=160)
        else:
            require(len(solutions) <= 1, "UAT checks for multiple solutions require an explicit scope.")
            scope = next(iter(seen_names), "customer-wide")
        key = (scope.casefold(), category)
        require(key not in seen_categories, "Duplicate UAT category for this scope.")
        seen_categories.add(key)
        require(not (category in SOLUTION_CHECKS and len(solutions) > 1 and scope.casefold() == "customer-wide"), "Solution presence, version and type checks must be scoped to one solution.")
        if category in SOLUTION_CHECKS and solutions:
            require(scope.casefold() in seen_names, "The UAT solution-check scope must match a solution in the matrix.")
        require(check.get("status") in UAT_STATUS, "Invalid UAT status.")
        refs = check.get("fact_ids", [])
        check_refs(refs, guide=False)
        if check["status"] in {"Verified", "Failed", "Not applicable"}:
            require(any(facts[ref]["confidence"] == "Confirmed" and any(supports_uat(e, category, check["status"], scope) for e in facts[ref].get("evidence", [])) for ref in refs), "A UAT result requires dated, category-appropriate deployment evidence; a repository, export, generic run or stakeholder report alone is not verification.")
        if "notes" in check:
            text(check["notes"], "UAT notes")
    data["_facts_by_id"] = facts
    return data


def render_fact(fact: dict) -> str:
    confidence = fact["confidence"]
    if confidence == "To be confirmed":
        return UNKNOWN
    if confidence == "Conflict found":
        return "Conflict found — To be confirmed"
    if confidence == "Inferred":
        return "Inferred: " + fact["statement"]
    return fact["statement"]


def joined(refs: list, facts: dict, *, environment: str | None = None, solution: str | None = None) -> str:
    if not refs:
        return UNKNOWN
    values = []
    for ref in refs:
        fact = facts[ref]
        value = render_fact(fact)
        if environment and fact["confidence"] == "Confirmed":
            proofs = environment_evidence(fact, environment, solution or "")
            if proofs and all(item["deployment_evidence"] == "stakeholder_report" for item in proofs):
                value = "Reported: " + value
        values.append(value)
    result = "; ".join(values)
    require(len(result) <= 300 and "\n" not in result and "\r" not in result, "Lookup text exceeds the concise limit or contains a line break.")
    return result


def solution_summary(ref: str, data: dict, relationship: str = "Confirmed") -> str:
    facts = data["_facts_by_id"]
    name = render_fact(facts[ref])
    solution = next((item for item in data.get("solutions", []) if item["name_fact"] == ref), None)
    label = name if relationship == "Confirmed" else f"{name} (relationship {relationship})"
    if not solution:
        return label
    fields = solution.get("fields", {})
    parts = [label]
    for field in ("Deployment method", "Managed/Unmanaged", "DEV", "UAT", "PROD"):
        if fields.get(field):
            env = field if field in {"DEV", "UAT", "PROD"} else None
            parts.append(f"{field}: {joined(fields[field], facts, environment=env, solution=name)}")
    return "\n".join(parts)


def recent_row(change: dict, data: dict) -> list[str]:
    facts = data["_facts_by_id"]
    items = change_work_items(change)
    description = change["change"]
    pbis = []
    feedbacks = []
    for work_item in items:
        item_type = work_item["type"]
        label = f"{item_type}: {work_item['number']}" if item_type != UNKNOWN else f"{work_item['number']} (type {UNKNOWN})"
        description += "\n" + label
        reference = label
        if work_item.get("url"):
            reference += "\n" + work_item["url"]
            if item_type.casefold() not in {"pbi", "product backlog item", "feedback"}:
                description += "\n" + work_item["url"]
        if item_type.casefold() in {"pbi", "product backlog item"}:
            pbis.append(reference)
        elif item_type.casefold() == "feedback":
            feedbacks.append(reference)
    if not items:
        description += "\nWork item: " + UNKNOWN
    solutions = []
    for link in change.get("solutions", []):
        solutions.append(solution_summary(link["name_fact"], data, link["relationship"]))
    prs = []
    authors = []
    pull_requests = change.get("pull_requests", [])
    for pr in pull_requests:
        label = "#" + str(pr["number"])
        if pr.get("target_branch"):
            label += " → " + pr["target_branch"]
        label += " (" + pr["state"]
        if pr.get("merged_on"):
            label += " " + date.fromisoformat(pr["merged_on"]).strftime("%d/%m/%Y")
        elif pr["state"] == "Merged":
            label += "; merge date: " + UNKNOWN
        label += ")\nTitle: " + pr.get("title", UNKNOWN)
        label += "\n" + pr["url"]
        prs.append(label)
        author = pr.get("author", UNKNOWN)
        authors.append(("#" + str(pr["number"]) + ": " if len(pull_requests) > 1 else "") + author)
    uat = change.get("uat")
    status = uat["status"] + (" (work item)" if uat["basis"] == "work_item" else " (reported)") if uat else UNKNOWN
    return [description, "\n".join(pbis) or UNKNOWN, "\n".join(feedbacks) or UNKNOWN,
            "; ".join(solutions) or UNKNOWN, "\n".join(prs) or UNKNOWN,
            "\n".join(authors) or UNKNOWN, status]


def work_item_labels(items: list[dict]) -> list[str]:
    labels = []
    kinds = set()
    for item in items:
        item_type = item["type"]
        kind = item_type.casefold()
        if kind in {"pbi", "product backlog item"}:
            item_type = "PBI"
            kinds.add("pbi")
        elif kind == "feedback":
            item_type = "Feedback"
            kinds.add("feedback")
        label = f"{item_type}: {item['number']}" if item_type != UNKNOWN else f"{item['number']} (type {UNKNOWN})"
        if item.get("reference_note"):
            label += " (" + item["reference_note"] + ")"
        if item.get("url"):
            label += "\n" + item["url"]
        if label not in labels:
            labels.append(label)
    if "pbi" not in kinds:
        labels.append("PBI: " + UNKNOWN)
    if "feedback" not in kinds:
        labels.append("Feedback: " + UNKNOWN)
    return labels


def solution_rows(data: dict) -> list[dict]:
    facts = data["_facts_by_id"]
    rows = []
    for solution in data.get("solutions", []):
        ref = solution["name_fact"]
        name = render_fact(facts[ref])
        fields = solution.get("fields", {})
        environments, dates, versions, people, linked_items, references = [], [], [], [], [], []
        if fields.get("Source version"):
            versions.append("Repository: " + joined(fields["Source version"], facts))
        for role in ("DEV", "UAT", "PROD"):
            refs = fields.get(role, [])
            if not refs:
                continue
            for fact_ref in refs:
                fact = facts[fact_ref]
                proofs = environment_evidence(fact, role, name)
                if fact["confidence"] != "Confirmed" or any(
                    item["deployment_evidence"] != "successful_import" for item in proofs
                ):
                    environments.append(role + ": " + joined([fact_ref], facts, environment=role, solution=name))
            for fact_ref in refs:
                if facts[fact_ref]["confidence"] != "Confirmed":
                    continue
                for evidence in environment_evidence(facts[fact_ref], role, name):
                    if evidence["deployment_evidence"] == "successful_import":
                        value = role + ": " + date.fromisoformat(evidence["observed_on"]).strftime("%d/%m/%Y")
                        if value not in dates:
                            dates.append(value)
                        version = role + ": " + evidence["version"] + (" (" + evidence["solution_type"] + ")" if evidence.get("solution_type") else "")
                        if version not in versions:
                            versions.append(version)
                        person = evidence.get("deployed_by", UNKNOWN)
                        if evidence.get("deployed_by_role"):
                            person += " (" + evidence["deployed_by_role"] + ")"
                        person = role + ": " + person
                        if person not in people:
                            people.append(person)
        for change in data.get("recent_changes", []):
            if any(link["name_fact"] == ref and link["relationship"] == "Confirmed" for link in change.get("solutions", [])):
                for item in change_work_items(change):
                    if item not in linked_items:
                        linked_items.append(item)
                for pr in change.get("pull_requests", []):
                    value = "#" + str(pr["number"]) + "\n" + pr["url"]
                    if value not in references:
                        references.append(value)
        if fields.get("Managed/Unmanaged"):
            versions.append(joined(fields["Managed/Unmanaged"], facts))
        cells = [name, "\n".join(versions) or UNKNOWN, "\n".join(environments) or UNKNOWN,
                 "\n".join(dates) or UNKNOWN, joined(fields.get("Publisher", []), facts),
                 "\n".join(people) or UNKNOWN]
        if data.get("azure_devops_pipeline_facts"):
            cells.append(joined(fields.get("Azure DevOps pipeline", []), facts))
        cells.append("\n\n".join(work_item_labels(linked_items) + references))
        rows.append({"cells": cells})
    columns = len(GUIDE_SOLUTION_COLUMNS) + bool(data.get("azure_devops_pipeline_facts"))
    return rows or [{"cells": [UNKNOWN] * columns}]


def pr_rows(data: dict) -> list[dict]:
    grouped = {}
    facts = data["_facts_by_id"]
    for change in data.get("recent_changes", []):
        for pr in change.get("pull_requests", []):
            pr_label = "#" + str(pr["number"]) + (" → " + pr["target_branch"] if pr.get("target_branch") else "") + "\n" + pr["url"]
            merged = date.fromisoformat(pr["merged_on"]).strftime("%d/%m/%Y") if pr.get("merged_on") else UNKNOWN
            items = change_work_items(change)
            solutions = []
            for link in change.get("solutions", []):
                name = render_fact(facts[link["name_fact"]])
                if link["relationship"] != "Confirmed":
                    name += " (relationship " + link["relationship"] + ")"
                if name not in solutions:
                    solutions.append(name)
            author = pr.get("author", UNKNOWN)
            display = pr.get("author_display_name")
            if display and display.casefold() != author.casefold():
                author = display + " — " + author
            row = [pr_label, pr.get("title", UNKNOWN), pr["state"], merged, "", "", author]
            existing = grouped.get(pr["url"])
            if existing is None:
                grouped[pr["url"]] = {"cells": row, "items": list(items), "solutions": solutions}
            else:
                require([existing["cells"][i] for i in (0, 1, 2, 3, 6)] == [row[i] for i in (0, 1, 2, 3, 6)], "Conflicting metadata for the same pull request.")
                for item in items:
                    if item not in existing["items"]:
                        existing["items"].append(item)
                for solution in solutions:
                    if solution not in existing["solutions"]:
                        existing["solutions"].append(solution)
    for entry in grouped.values():
        entry["cells"][4] = "\n\n".join(work_item_labels(entry["items"]))
        entry["cells"][5] = "\n".join(entry["solutions"]) or UNKNOWN
    return [{"cells": entry["cells"]} for entry in grouped.values()]


def prepare_word(data: dict, document_hash: str) -> dict:
    require(bool(re.fullmatch(r"[a-fA-F0-9]{64}", document_hash)), "A valid document SHA-256 hash is required.")
    facts = data["_facts_by_id"]
    solution_columns = list(GUIDE_SOLUTION_COLUMNS)
    if data.get("azure_devops_pipeline_facts"):
        solution_columns.insert(-1, GUIDE_PIPELINE_COLUMN)
    sections = [
        {"heading": "Solutions overview", "paragraphs": ["Environment evidence and import dates are historical unless current installation has been verified; PR links identify source changes, not deployment."],
         "tables": [{"headers": solution_columns, "rows": solution_rows(data)}]},
        {"heading": "Recent PRs"},
    ]
    if data.get("deployment_approach"):
        approach_rows = [
            {"cells": [topic, joined(data["deployment_approach"].get(topic, []), facts)]}
            for topic in DEPLOYMENT_APPROACH_TOPICS
        ]
        sections.insert(0, {"heading": "Deployment approach", "tables": [{"headers": ["Topic", "Deployment information"], "rows": approach_rows}]})
    prs = pr_rows(data)
    if prs:
        recent_pr_section = next(section for section in sections if section["heading"] == "Recent PRs")
        recent_pr_section["tables"] = [{"headers": list(GUIDE_PR_COLUMNS), "rows": prs}]
    else:
        recent_pr_section = next(section for section in sections if section["heading"] == "Recent PRs")
        recent_pr_section["paragraphs"] = ["Recent pull requests: " + UNKNOWN + "."]
    uat_rows = []
    for change in data.get("recent_changes", []):
        if change.get("uat"):
            row = recent_row(change, data)
            uat_rows.append({"cells": [row[0], row[1], row[2], row[3], row[6]]})
    if uat_rows:
        sections.append({"heading": "Work items in validation", "tables": [{"headers": list(GUIDE_UAT_COLUMNS), "rows": uat_rows}]})
    if data.get("exceptions"):
        sections.append({"heading": "Exceptions / Important Notes", "paragraphs": [joined([ref], facts) for ref in data["exceptions"]]})
    if data.get("steps"):
        sections.insert(0, {"heading": "Deployment steps", "paragraphs": [f"{i}. {render_fact(facts[ref])}" for i, ref in enumerate(data["steps"], 1)]})
    if data.get("deployment_approach") and data.get("steps"):
        approach_section = next(section for section in sections if section["heading"] == "Deployment approach")
        sections.remove(approach_section)
        steps_index = next(i for i, section in enumerate(sections) if section["heading"] == "Deployment steps")
        sections.insert(steps_index, approach_section)
    entry = {
        "customer": data["customer"], "customer_heading_level": data["customer_heading_level"],
        "document_sha256": document_hash, "researched_on": data["researched_on"],
        "sections": sections, "sources": ["Validated internal evidence retained in the inventory."],
        "enforce_compact_lookup": True,
    }
    if data.get("customer_parent_heading"):
        entry["customer_parent_heading"] = data["customer_parent_heading"]
    if data.get("overview"):
        parts = [render_fact(facts[ref]) for ref in data["overview"]]
    else:
        parts = [joined(data.get("lookup", {}).get(topic, []), facts) for topic in ("Deployment method", "DEV -> UAT") if data.get("lookup", {}).get(topic)]
    overview = ". ".join(part.rstrip(".; ") for part in parts) + "." if parts else "Deployment process: To be confirmed."
    require(len(overview) <= 320 and "\n" not in overview and "\r" not in overview, "Overview exceeds the concise limit or contains a line break.")
    entry["overview"] = {"paragraphs": [overview]}
    return entry


def render_chat(data: dict) -> str:
    entry = prepare_word(data, "0" * 64)
    result = [entry["customer"], "", entry["overview"]["paragraphs"][0]]
    def row(values: list[str]) -> str:
        return "| " + " | ".join(value.replace("|", "\\|").replace("\n", "<br>") for value in values) + " |"
    for section in entry["sections"]:
        result.extend(["", section["heading"], ""])
        result.extend(section.get("paragraphs", []))
        for table in section.get("tables", []):
            result.extend([row(table["headers"]), row(["---"] * len(table["headers"]))])
            for item in table["rows"]:
                cells = list(item["cells"])
                if table["headers"] == list(GUIDE_PR_COLUMNS) and "\n" in cells[0]:
                    label, url = cells[0].split("\n", 1)
                    cells[0] = f"[{label}]({url})"
                result.append(row(cells))
    return "\n".join(result)


def workbook_rows(customers: list[dict]) -> dict:
    sheets = {
        "Summary": [["Customer", "Research date", "Activity status"]],
        "Facts and Evidence": [["Customer", "ID", "Classification", "Confidence", "Finding", "Source type", "Source", "Repository", "File", "Lines", "Workflow", "Solution export", "Deployment evidence", "Environment", "Environment role", "Observed on", "Solution", "Version", "Solution type", "Deployed by", "Deployment person role"]],
        "Solutions": [["Customer"] + list(SOLUTION_COLUMNS)],
        "Recent changes": [["Customer"] + list(REFERENCE_COLUMNS) + ["Evidence fact IDs"]],
        "UAT Checklist": [["Customer", "Scope", "Check", "Status", "Notes", "Evidence fact IDs"]],
        "Legend": [
            ["Code", "Meaning"],
            ["A", "Stable customer lookup guide"],
            ["B", "Individual Azure DevOps deployment record"],
            ["C", "Technical evidence only"],
            ["D", "Open question"],
            ["Confirmed", "Supported by recorded evidence"],
            ["Inferred", "Hypothesis; not independently confirmed"],
            ["To be confirmed", "Unknown or not verified"],
            ["Conflict found", "Sources disagree; resolve before relying on the finding"],
        ],
    }
    for data in customers:
        facts = data["_facts_by_id"]
        customer = data["customer"]
        sheets["Summary"].append([customer, data["researched_on"], data["activity_status"]])
        for fact in data["facts"]:
            evidence = fact.get("evidence") or [{}]
            for item in evidence:
                sheets["Facts and Evidence"].append([customer, fact["id"], fact["classification"], fact["confidence"], fact["statement"], item.get("type", ""), item.get("source", ""), item.get("repository", ""), item.get("file", ""), item.get("lines", ""), item.get("workflow", ""), item.get("solution_export", ""), item.get("deployment_evidence", ""), item.get("environment", ""), item.get("environment_role", ""), item.get("observed_on", ""), item.get("solution", ""), item.get("version", ""), item.get("solution_type", ""), item.get("deployed_by", ""), item.get("deployed_by_role", "")])
        solution_names = []
        for solution in data.get("solutions", []):
            fields = solution.get("fields", {})
            name = joined([solution["name_fact"]], facts)
            solution_names.append(name)
            sheets["Solutions"].append([customer, name] + [joined(fields.get(k, []), facts, environment=k if k in {"DEV", "UAT", "PROD"} else None, solution=name) for k in SOLUTION_COLUMNS[1:]])
        for change in data.get("recent_changes", []):
            refs = [change["evidence_fact"]]
            refs.extend(item["evidence_fact"] for item in change_work_items(change))
            refs.extend(link["evidence_fact"] for link in change.get("solutions", []) if link.get("evidence_fact"))
            refs.extend(pr["evidence_fact"] for pr in change.get("pull_requests", []))
            if change.get("uat"):
                refs.append(change["uat"]["evidence_fact"])
            sheets["Recent changes"].append([customer] + recent_row(change, data) + [", ".join(dict.fromkeys(refs))])
        scopes = solution_names or ["Customer-wide"]
        checks = {}
        for check in data.get("uat_checks", []):
            scope = check.get("scope") or (solution_names[0] if solution_names else "Customer-wide")
            checks[(scope.casefold(), check["category"])] = check
            if scope.casefold() not in {existing.casefold() for existing in scopes}:
                scopes.append(scope)
        for scope in scopes:
            for category in UAT_CATEGORIES:
                check = checks.get((scope.casefold(), category), {})
                sheets["UAT Checklist"].append([customer, scope, category, check.get("status", UNKNOWN), check.get("notes", ""), ", ".join(check.get("fact_ids", []))])
    return sheets


def column_name(index: int) -> str:
    output = ""
    while index:
        index, remainder = divmod(index - 1, 26)
        output = chr(65 + remainder) + output
    return output


def make_xlsx(sheets: dict) -> bytes:
    reject_secrets(sheets)
    out = io.BytesIO()
    names = list(sheets)
    content_types = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">', '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>', '<Default Extension="xml" ContentType="application/xml"/>', '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>', '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>']
    content_types.extend(f'<Override PartName="/xl/worksheets/sheet{i}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' for i in range(1, len(names) + 1))
    content_types.append('</Types>')
    root_rels = '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>'
    workbook = ['<?xml version="1.0" encoding="UTF-8"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>']
    workbook.extend(f'<sheet name={quoteattr(name)} sheetId="{i}" r:id="rId{i}"/>' for i, name in enumerate(names, 1))
    workbook.append('</sheets></workbook>')
    rels = ['<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">']
    rels.extend(f'<Relationship Id="rId{i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet{i}.xml"/>' for i in range(1, len(names) + 1))
    rels.append(f'<Relationship Id="rId{len(names)+1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>')
    styles = '<?xml version="1.0" encoding="UTF-8"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/></cellXfs></styleSheet>'
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", "".join(content_types))
        z.writestr("_rels/.rels", root_rels)
        z.writestr("xl/workbook.xml", "".join(workbook))
        z.writestr("xl/_rels/workbook.xml.rels", "".join(rels))
        z.writestr("xl/styles.xml", styles)
        for number, name in enumerate(names, 1):
            rows = sheets[name]
            columns = max((len(row) for row in rows), default=1)
            xml = [f'<?xml version="1.0" encoding="UTF-8"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews><cols><col min="1" max="{columns}" width="25" customWidth="1"/></cols><sheetData>']
            for index, row in enumerate(rows, 1):
                xml.append(f'<row r="{index}">')
                for col, value in enumerate(row, 1):
                    value = str(value)
                    require(len(value) <= 32767 and not CONTROL.search(value), "Excel cell contains unsupported data.")
                    style = ' s="1"' if index == 1 else ""
                    xml.append(f'<c r="{column_name(col)}{index}" t="inlineStr"{style}><is><t xml:space="preserve">{escape(value)}</t></is></c>')
                xml.append('</row>')
            xml.append('</sheetData></worksheet>')
            z.writestr(f"xl/worksheets/sheet{number}.xml", "".join(xml))
    return out.getvalue()


def deployment_template() -> str:
    template_path = Path(__file__).resolve().parent.parent / "templates" / "azure-devops-deployment-template.md"
    try:
        template = template_path.read_text(encoding="utf-8")
    except OSError as exc:
        raise ValidationError("The deployment template is missing.") from exc
    require(all(f"| {field} |" in template for field in DEPLOYMENT_FIELDS), "The deployment template is incomplete.")
    return template


def write_new(path: Path, payload: bytes) -> None:
    require(path.parent.is_dir(), "The output directory must already exist.")
    created = False
    try:
        with path.open("xb") as stream:
            created = True
            stream.write(payload)
    except FileExistsError as exc:
        raise ValidationError("An output file already exists; choose a new path rather than overwriting it.") from exc
    except OSError:
        if created:
            path.unlink(missing_ok=True)
        raise


def load_json(path: Path) -> object:
    try:
        with path.open("r", encoding="utf-8-sig") as stream:
            return json.load(stream)
    except (OSError, json.JSONDecodeError) as exc:
        raise ValidationError("Unable to read the JSON input.") from exc


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    sub = parser.add_subparsers(dest="command", required=True)
    for name in ("validate", "check-secrets", "chat"):
        item = sub.add_parser(name)
        item.add_argument("--input", required=True, type=Path)
    word = sub.add_parser("word-input")
    word.add_argument("--input", required=True, type=Path)
    word.add_argument("--document-hash", required=True)
    word.add_argument("--output", required=True, type=Path)
    bundle = sub.add_parser("support")
    bundle.add_argument("--input", required=True, action="append", type=Path)
    bundle.add_argument("--excel", required=True, type=Path)
    bundle.add_argument("--template", required=True, type=Path)
    args = parser.parse_args(argv)
    try:
        if args.command == "support":
            customers = [validate(load_json(path)) for path in args.input]
            require(len({item["customer"].casefold() for item in customers}) == len(customers), "Duplicate customer inputs.")
            require(args.excel.suffix.lower() == ".xlsx" and args.template.suffix.lower() == ".md", "Expected .xlsx and .md output paths.")
            require(args.excel.resolve() != args.template.resolve(), "Output paths must differ.")
            require(args.excel.parent.is_dir() and args.template.parent.is_dir(), "The output directories must already exist.")
            require(not args.excel.exists(), "The evidence workbook already exists; choose a new path rather than overwriting it.")
            excel = make_xlsx(workbook_rows(customers))
            template = deployment_template().encode("utf-8")
            reject_secrets(template.decode("utf-8"))
            template_exists = args.template.exists()
            if template_exists:
                require(args.template.is_file() and args.template.read_bytes() == template, "The existing deployment template differs; preserve and reconcile it before generating outputs.")
            write_new(args.excel, excel)
            try:
                if not template_exists:
                    write_new(args.template, template)
            except Exception:
                args.excel.unlink(missing_ok=True)
                raise
            print("Evidence workbook created; deployment template " + ("reused." if template_exists else "created."))
            return 0
        raw = load_json(args.input)
        if args.command == "check-secrets":
            reject_secrets(raw)
            return 0
        data = validate(raw)
        if args.command == "validate":
            print("Validation passed.")
        elif args.command == "chat":
            if hasattr(sys.stdout, "reconfigure"):
                sys.stdout.reconfigure(encoding="utf-8")
            print(render_chat(data))
        elif args.command == "word-input":
            payload = json.dumps(prepare_word(data, args.document_hash), ensure_ascii=False, indent=2).encode("utf-8")
            write_new(args.output, payload)
            print("Word merge input created.")
        return 0
    except ValidationError as exc:
        print(str(exc), file=sys.stderr)
        return 2
    except OSError:
        print("An output operation failed; check the paths and permissions.", file=sys.stderr)
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
