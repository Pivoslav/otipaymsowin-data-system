"""Form data defaults and conversion between UI state and form_utils dicts."""

from __future__ import annotations

from copy import deepcopy
from typing import Any, Dict, List

PRIORITY_SERVICES = [
    "Housing", "Income", "Basic Needs", "Employment", "Education",
    "Professional Training", "Physical Health", "Mental Health",
    "Substance Use", "ID Assistance",
]

PRONOUN_OPTIONS = ["He/Him", "They/Them", "She/Her", "Other"]
MARITAL_STATUS_OPTIONS = ["Single", "Married", "Divorced", "Common Law", "Other"]
RELEASE_STATUS_OPTIONS = ["Day Parole", "Full Parole", "Other"]
CONTACT_METHOD_OPTIONS = ["Phone", "Email"]

DOMAINS = [
    "Housing", "Income", "Employment", "Basic Needs",
    "Mental Health", "Physical Health", "Substance Use", "Education/Training",
]

CULTURAL_OPTIONS = [
    "Circles with Elders/Knowledge Keepers", "Cultural Teachings", "Ceremonies (Sweat)",
    "Land Based Learnings", "ART", "Language Learning",
]

LIFE_SKILLS_OPTIONS = [
    "Money Management", "Budgeting", "Cooking", "Partner", "Safety Planning",
]

REPORT_BACK_SERVICES = [
    "Housing", "Income", "Employment", "Career Training", "Education/Training",
    "Basic Needs", "Mental Health", "Physical Health", "Substance Use",
    "Cultural Connections", "Life Skills Programs", "Others",
]


INTAKE_PRIORITY_OPTIONS = ["Urgent", "Important but not Urgent", "Not important", "Other"]

REFERRAL_STATUSES = [
    "New",
    "Assigned",
    "Intake Scheduled",
    "Active",
    "Closed",
    "Declined",
]


def empty_domain() -> Dict[str, str]:
    return {
        "priority": "Not important",
        "priority_other": "",
        "tried": "",
        "worked": "",
        "barriers": "",
        "resource": "",
    }


def empty_intake_form(participant_name: str = "", intake_date: str = "") -> Dict[str, Any]:
    return {
        "participant_name": participant_name,
        "intake_date": intake_date,
        "activities_incarcerated": "",
        "domains": {d: empty_domain() for d in DOMAINS},
        "cultural": [],
        "life_skills": [],
        "safety_planning": "",
    }


def empty_referral_form() -> Dict[str, Any]:
    return {
        "legal_first": "",
        "legal_last": "",
        "middle_name": "",
        "preferred_name": "",
        "pronouns": "",
        "pronouns_other": "",
        "marital_status": "",
        "marital_status_other": "",
        "dob": "",
        "birthplace": "",
        "health_care": "",
        "sin": "",
        "fps_orca": "",
        "release_status": "",
        "release_status_other": "",
        "release_date": "",
        "web_date": "",
        "release_conditions": "",
        "court_dates": "",
        "priority_services": [],
        "cultural_interests": [],
        "life_skills": [],
        "address": "",
        "city": "Edmonton",
        "province": "AB",
        "postal_code": "",
        "phone": "",
        "email": "",
        "contact_method": "Phone",
        "referrer_name": "",
        "referrer_phone": "",
        "referrer_email": "",
        "referrer_contact": "Email",
        "charges_conditions": "",
        "completion_date": "",
        "completed_by": "",
    }


def empty_service_row() -> Dict[str, str]:
    return {"date": "", "notes": ""}


def empty_privacy_notification(participant_name: str = "", worker_name: str = "") -> Dict[str, Any]:
    return {
        "participant_name": participant_name,
        "notification_date": "",
        "participant_understands": False,
        "participant_signature": "",
        "worker_name": worker_name,
        "worker_signature": "",
    }


def empty_report_back(participant_name: str = "", referral_id: str = "") -> Dict[str, Any]:
    return {
        "participant": participant_name,
        "referral_id": referral_id,
        "report_date": "",
        "worker": "",
        "prepared_by": "",
        "referrer": "",
        "services": {s: empty_service_row() for s in REPORT_BACK_SERVICES},
    }


def privacy_is_filled(form: Dict[str, Any]) -> bool:
    if not form:
        return False
    return bool(
        str(form.get("notification_date", "")).strip()
        or str(form.get("participant_signature", "")).strip()
        or form.get("participant_understands")
    )


def report_is_filled(form: Dict[str, Any]) -> bool:
    if not form:
        return False
    if str(form.get("report_date", "")).strip() and str(form.get("prepared_by", form.get("worker", ""))).strip():
        return True
    for block in form.get("services", {}).values():
        if str(block.get("notes", "")).strip() or str(block.get("date", "")).strip():
            return True
    return bool(str(form.get("progress", "")).strip())


def intake_is_filled(form: Dict[str, Any]) -> bool:
    if not form:
        return False
    if str(form.get("participant_name", "")).strip() or str(form.get("intake_date", "")).strip():
        return True
    if str(form.get("activities_incarcerated", "")).strip():
        return True
    for block in form.get("domains", {}).values():
        if any(str(block.get(k, "")).strip() for k in ("tried", "worked", "barriers", "resource")):
            return True
        if block.get("priority") and block.get("priority").strip().lower() not in ("not important",):
            return True
    if form.get("cultural") or form.get("life_skills"):
        return True
    return bool(str(form.get("safety_planning", "")).strip())


def sync_queue_from_referral_form(record: Dict[str, Any], form: Dict[str, Any]) -> None:
    record["legalFirst"] = form.get("legal_first", "")
    record["legalLast"] = form.get("legal_last", "")
    record["preferredName"] = form.get("preferred_name", "")
    record["phone"] = form.get("phone", "")
    record["email"] = form.get("email", "")
    record["releaseStatus"] = form.get("release_status", "")
    record["priorityServices"] = list(form.get("priority_services") or [])
    record["referrerName"] = form.get("referrer_name", "")
