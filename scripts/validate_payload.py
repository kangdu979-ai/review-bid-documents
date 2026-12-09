#!/usr/bin/env python3
"""Deterministic business-rule validation for a bid-review result JSON.

This complements JSON Schema validation and uses only Python's standard library.
"""

from __future__ import annotations

import argparse
import json
from pathlib import Path
from typing import Any


ROOT_REQUIRED = {
    "schema_version", "review_id", "generated_at", "review_stage", "project", "files",
    "parsing_summary", "dashboard", "findings", "manual_reviews", "tender_conflicts",
    "limitations", "summary", "overall_status", "can_enter_next_stage"
}
STAGES = {"INITIAL", "SECONDARY", "FINAL", "COMPREHENSIVE"}
OVERALL = {"PASS", "FAIL", "MANUAL_REVIEW_REQUIRED"}
RISKS = {"A", "B", "C"}
REVIEW_STATUSES = {"OPEN", "FIXED_PENDING_REVIEW", "CLOSED"}
STANDARD_DOMAINS = {
    "QUALIFICATION", "COMPLIANCE", "STAR_MANDATORY", "ATTACHMENT_FORMAT",
    "IMPORTANT_TABLES", "PAGE_REFERENCES", "CERTIFICATE_VALIDITY", "SIGNATURE_STAMP",
    "CROSS_FILE_CONSISTENCY", "VERSION_DIFF"
}
BRANCH_DOMAINS = {"TECHNICAL_DEVIATION": "TECHNICAL_RESPONSE", "SCORING": "SCORING"}
BRANCHES = {"STANDARD", *BRANCH_DOMAINS}
DOMAINS = STANDARD_DOMAINS | set(BRANCH_DOMAINS.values())
ITEM_STATUSES = {"PASS", "NEEDS_FIX", "MANUAL_REVIEW", "NOT_REVIEWED", "NOT_APPLICABLE"}


def require(condition: bool, message: str, errors: list[str]) -> None:
    if not condition:
        errors.append(message)


def validate_location(loc: Any, path: str, errors: list[str]) -> None:
    require(isinstance(loc, dict), f"{path} must be an object", errors)
    if not isinstance(loc, dict):
        return
    for key in ("file_id", "file_name", "section", "pdf_page", "printed_page"):
        require(key in loc, f"{path}.{key} is required", errors)


def coverage_is_complete(data: dict[str, Any]) -> bool:
    if data["parsing_summary"].get("coverage_complete") is not True:
        return False
    for file in data["files"]:
        if file.get("parse_status") != "READABLE":
            return False
        if file.get("file_type") == "PDF":
            count = file.get("page_count")
            pages = file.get("covered_pages", [])
            if not isinstance(count, int) or count < 1:
                return False
            if any(not isinstance(page, int) or not 1 <= page <= count for page in pages):
                return False
            if len(set(pages)) != count:
                return False
    return True


def expected_decision(data: dict[str, Any]) -> tuple[str, bool | None]:
    if any(f["risk_level"] in {"A", "B"} and f["review_status"] != "CLOSED"
           for f in data["findings"]):
        return "FAIL", False

    branches = data.get("branch", ["STANDARD"])
    reviewed = {row["domain"] for row in data["dashboard"] if row["status"] != "NOT_REVIEWED"}
    items = data.get("review_items")
    if items is not None:
        item_domains = {item["domain"] for item in items}
        reviewed &= item_domains

    missing_scope = any(
        not (reviewed & STANDARD_DOMAINS) if branch == "STANDARD"
        else BRANCH_DOMAINS[branch] not in reviewed
        for branch in branches
    )
    critical_manual = any(item.get("blocks_conclusion") and item.get("status") == "OPEN"
                          for item in data["manual_reviews"])
    critical_conflict = any(item.get("blocks_conclusion", True) for item in data["tender_conflicts"])
    pending_item = any(
        item.get("blocks_conclusion", True)
        and item["status"] in {"NOT_REVIEWED", "MANUAL_REVIEW", "NEEDS_FIX"}
        for item in (items or [])
    )
    if (missing_scope or critical_manual or critical_conflict
            or pending_item or not coverage_is_complete(data)):
        return "MANUAL_REVIEW_REQUIRED", None
    return "PASS", True


def validate(data: dict[str, Any]) -> list[str]:
    if not isinstance(data, dict):
        return ["Result must be an object"]
    errors: list[str] = []
    missing = sorted(ROOT_REQUIRED - set(data))
    require(not missing, f"Missing root keys: {', '.join(missing)}", errors)
    require(data.get("schema_version") == "1.0.0", "schema_version must be 1.0.0", errors)
    branches = data.get("branch", ["STANDARD"])
    valid_branches = isinstance(branches, list) and bool(branches) and all(
        isinstance(branch, str) and branch in BRANCHES for branch in branches
    )
    require(valid_branches and len(set(branches)) == len(branches),
            "branch must contain unique supported values", errors)
    stage = data.get("review_stage")
    require((isinstance(stage, str) and stage in STAGES)
            or (stage is None and valid_branches and "STANDARD" not in branches),
            "STANDARD requires an explicit review stage", errors)
    if errors:
        return errors
    require(data.get("overall_status") in OVERALL, "Invalid overall_status", errors)
    for key in ("files", "dashboard", "findings", "manual_reviews", "tender_conflicts", "review_items"):
        records = data.get(key, [])
        require(isinstance(records, list) and all(isinstance(row, dict) for row in records),
                f"{key} must be an array of objects", errors)
    require(isinstance(data["parsing_summary"], dict), "parsing_summary must be an object", errors)
    if errors:
        return errors

    roles = {file.get("role") for file in data["files"]}
    require({"TENDER", "BID"} <= roles, "Tender and bid file records are required", errors)

    dashboard = data.get("dashboard", [])
    dashboard_domains = {row.get("domain") for row in dashboard}
    required_domains = DOMAINS if "branch" in data else STANDARD_DOMAINS
    require(required_domains <= dashboard_domains and len(dashboard_domains) == len(dashboard),
            "dashboard must contain one row for each review domain", errors)
    allowed_domains = set(STANDARD_DOMAINS) if "STANDARD" in branches else set()
    allowed_domains.update(BRANCH_DOMAINS[branch] for branch in branches if branch in BRANCH_DOMAINS)
    for row in dashboard:
        require("status" in row, "dashboard item must have a status", errors)
        if row.get("domain") not in allowed_domains:
            require(row.get("status") == "NOT_REVIEWED",
                    f"{row.get('domain')} is outside the selected branches", errors)

    findings = data.get("findings", [])
    require(isinstance(findings, list), "findings must be an array", errors)
    finding_ids: set[str] = set()
    for idx, item in enumerate(findings):
        path = f"findings[{idx}]"
        require(isinstance(item, dict), f"{path} must be an object", errors)
        if not isinstance(item, dict):
            continue
        finding_id = item.get("finding_id")
        require(isinstance(finding_id, str) and bool(finding_id), f"{path}.finding_id is required", errors)
        require(finding_id not in finding_ids, f"Duplicate finding_id: {finding_id}", errors)
        finding_ids.add(finding_id)
        require(item.get("risk_level") in RISKS, f"{path}.risk_level is invalid", errors)
        require(item.get("review_status") in REVIEW_STATUSES, f"{path}.review_status is invalid", errors)
        validate_location(item.get("bid_location"), f"{path}.bid_location", errors)
        basis = item.get("tender_basis")
        require(isinstance(basis, dict), f"{path}.tender_basis is required", errors)
        if isinstance(basis, dict):
            validate_location(basis.get("location"), f"{path}.tender_basis.location", errors)
            require(bool(basis.get("exact_text")), f"{path}.tender_basis.exact_text is required", errors)
        require(bool(item.get("current_content")), f"{path}.current_content is required", errors)
        require(bool(item.get("difference")), f"{path}.difference is required", errors)
        require(bool(item.get("corrective_action")), f"{path}.corrective_action is required", errors)

    manual = data.get("manual_reviews", [])
    require(isinstance(manual, list), "manual_reviews must be an array", errors)
    for idx, item in enumerate(manual):
        path = f"manual_reviews[{idx}]"
        require(isinstance(item, dict), f"{path} must be an object", errors)
        if isinstance(item, dict):
            validate_location(item.get("location"), f"{path}.location", errors)
            require(isinstance(item.get("blocks_conclusion"), bool),
                    f"{path}.blocks_conclusion must be boolean", errors)

    conflicts = data.get("tender_conflicts", [])
    require(isinstance(conflicts, list), "tender_conflicts must be an array", errors)
    for idx, item in enumerate(conflicts):
        evidences = item.get("evidences", []) if isinstance(item, dict) else []
        require(len(evidences) >= 2, f"tender_conflicts[{idx}] needs at least two evidences", errors)
        require(item.get("status") == "MANUAL_REVIEW", f"tender_conflicts[{idx}].status must be MANUAL_REVIEW", errors)

    item_ids: set[str] = set()
    for item in data.get("review_items", []):
        item_id = item.get("item_id")
        require(isinstance(item_id, str) and bool(item_id) and item_id not in item_ids,
                "review_items must have unique non-empty item_id values", errors)
        if isinstance(item_id, str):
            item_ids.add(item_id)
        require(item.get("domain") in allowed_domains and item.get("status") in ITEM_STATUSES,
                f"{item_id}: invalid domain or status", errors)
        if item.get("status") == "PASS":
            basis = item.get("tender_basis")
            require(isinstance(basis, dict) and bool(basis.get("exact_text")) and bool(item.get("bid_locations")),
                    f"{item_id}: PASS requires tender evidence and bid locations", errors)

    for item in findings + manual:
        require(item.get("domain") in allowed_domains,
                f"{item.get('domain')} has findings or manual reviews outside the selected branches", errors)
    if errors:
        return errors

    expected_status, expected_gate = expected_decision(data)
    require(data.get("overall_status") == expected_status,
            f"overall_status must be {expected_status} by deterministic conclusion rules", errors)
    require(data.get("can_enter_next_stage") is expected_gate,
            f"can_enter_next_stage must be {expected_gate!r}", errors)

    summary = data.get("summary", {})
    if isinstance(summary, dict):
        expected_counts = {
            "a_count": sum(1 for x in findings if x.get("risk_level") == "A"),
            "b_count": sum(1 for x in findings if x.get("risk_level") == "B"),
            "c_count": sum(1 for x in findings if x.get("risk_level") == "C"),
            "manual_count": len(manual),
            "conflict_count": len(conflicts),
            "open_finding_count": sum(x["review_status"] != "CLOSED" for x in findings)
        }
        for key, value in expected_counts.items():
            require(summary.get(key) == value, f"summary.{key} must be {value}", errors)
    return errors


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("input", type=Path)
    args = parser.parse_args()
    with args.input.open("r", encoding="utf-8") as handle:
        data = json.load(handle)
    errors = validate(data)
    if errors:
        for error in errors:
            print(f"ERROR: {error}")
        raise SystemExit(1)
    print("Payload validation: OK")


if __name__ == "__main__":
    main()
