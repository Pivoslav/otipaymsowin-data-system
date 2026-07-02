"""Generate demo participant folders with filled Word forms and PDFs."""

from __future__ import annotations

import json
import shutil
from pathlib import Path

from form_data import empty_intake_form, empty_privacy_notification, empty_report_back
from form_utils import fill_referral_form, regenerate_participant_documents
from status_tracking import seed_status_log, write_sharepoint_sync_files
from form_tracking import seed_form_change_log
from app_paths import data_dir, participant_folder

ROOT = Path(__file__).resolve().parent
DEMO_DATA = data_dir()
PARTICIPANTS = data_dir() / "Participants"
INBOX = data_dir() / "Inbox"


JAMES = {
    "legal_first": "James",
    "legal_last": "Cardinal",
    "preferred_name": "Jamie",
    "middle_name": "Robert",
    "pronouns": "He/Him",
    "marital_status": "Single",
    "dob": "1988-11-02",
    "birthplace": "Edmonton, AB, Canada",
    "release_status": "Full Parole",
    "release_date": "2026-06-01",
    "web_date": "2027-11-02",
    "release_conditions": "Curfew 10pm; no contact with co-accused.",
    "court_dates": "No",
    "priority_services": ["Housing", "Employment", "Mental Health"],
    "cultural_interests": ["Circles with Elders", "Land Based Teachings"],
    "life_skills": ["Money Management", "Cooking"],
    "address": "8712 106 St NW",
    "city": "Edmonton",
    "province": "AB",
    "postal_code": "T6E 3K4",
    "phone": "780-555-0142",
    "email": "jamie.cardinal.demo@example.com",
    "contact_method": "Phone",
    "referrer_name": "Sarah Mitchell (Parole Officer)",
    "referrer_phone": "780-555-3300",
    "referrer_email": "s.mitchell@gov.ab.ca",
    "referrer_contact": "Email",
    "charges_conditions": "Historical property offence — disclosure on file with referrer.",
    "completion_date": "2026-06-17",
    "completed_by": "Sarah Mitchell",
}

MARIA = {
    "legal_first": "Maria",
    "legal_last": "Whiteduck",
    "preferred_name": "Maria",
    "pronouns": "She/Her",
    "marital_status": "Divorced",
    "dob": "1985-07-19",
    "birthplace": "Maskwacis, AB, Canada",
    "release_status": "Full Parole",
    "release_date": "2026-06-01",
    "web_date": "2026-08-15",
    "release_conditions": "Weekly reporting to parole officer.",
    "court_dates": "No",
    "priority_services": ["Housing", "Mental Health", "Substance Use", "Cultural Connection"],
    "cultural_interests": ["Circles with Elders", "Ceremonies", "Land Based Teachings", "Art"],
    "life_skills": ["Money Management", "Budgeting", "Cooking"],
    "address": "4521 Calgary Trail NW",
    "city": "Edmonton",
    "province": "AB",
    "postal_code": "T6H 4A6",
    "phone": "780-555-0165",
    "email": "maria.whiteduck.demo@example.com",
    "contact_method": "Email",
    "referrer_name": "Sarah Mitchell (Parole Officer)",
    "referrer_phone": "780-555-3300",
    "referrer_email": "s.mitchell@gov.ab.ca",
    "referrer_contact": "Email",
    "charges_conditions": "",
    "completion_date": "2026-06-08",
    "completed_by": "Sarah Mitchell",
}

DANIEL = {
    "legal_first": "Daniel",
    "legal_last": "Rain",
    "preferred_name": "Dan",
    "pronouns": "He/Him",
    "marital_status": "Single",
    "dob": "1991-03-08",
    "birthplace": "Edmonton, AB, Canada",
    "release_status": "Day Parole",
    "release_date": "2026-06-15",
    "web_date": "2028-03-08",
    "release_conditions": "Report to parole officer weekly. No contact with co-accused.",
    "court_dates": "No upcoming dates",
    "priority_services": ["Income", "Basic Needs", "ID Assistance"],
    "cultural_interests": ["Circles with Elders", "Language Learning"],
    "life_skills": ["Budgeting", "Cooking"],
    "address": "12304 118 Ave NW",
    "city": "Edmonton",
    "province": "AB",
    "postal_code": "T5E 5K8",
    "phone": "780-555-0198",
    "email": "dan.rain.demo@example.com",
    "contact_method": "Phone",
    "referrer_name": "Marcus Okemaw (Community Program)",
    "referrer_phone": "780-555-4401",
    "referrer_email": "community.program@gov.ab.ca",
    "referrer_contact": "Email",
    "charges_conditions": "Probation order — theft under $5000 (2023)",
    "completion_date": "2026-06-21",
    "completed_by": "Marcus Okemaw",
}

MARIA_INTAKE = {
    "participant_name": "Maria Whiteduck",
    "intake_date": "2026-06-10",
    "activities_incarcerated": "Completed carpentry program; participated in cultural circles; AA meetings.",
    "domains": {
        "Housing": {
            "priority": "Urgent",
            "tried": "Applied for subsidized housing",
            "worked": "Temporary shelter placement",
            "barriers": "Wait lists; ID requirements",
            "resource": "Yes — Boyle Street Community Services",
        },
        "Income": {
            "priority": "Important but not Urgent",
            "tried": "AISH application started",
            "worked": "Previous AISH approved pre-incarceration",
            "barriers": "Documentation gaps",
            "resource": "In progress",
        },
        "Employment": {
            "priority": "Important but not Urgent",
            "tried": "Resume workshop",
            "worked": "Carpentry certificate from institution",
            "barriers": "Record disclosure concerns",
            "resource": "No",
        },
        "Mental Health": {
            "priority": "Urgent",
            "tried": "Counselling referral",
            "worked": "Past counselling helpful",
            "barriers": "Transportation",
            "resource": "Pending intake",
        },
        "Substance Use": {
            "priority": "Important but not Urgent",
            "tried": "AA/NA meetings",
            "worked": "AA in institution",
            "barriers": "Community triggers",
            "resource": "Yes — weekly AA meeting",
        },
    },
    "cultural": [
        "Circles with Elders/Knowledge Keepers",
        "Ceremonies (Sweat)",
        "Land Based Learnings",
        "ART",
    ],
    "life_skills": ["Money Management", "Budgeting", "Cooking", "Partner"],
    "safety_planning": "Safety planning reviewed — no immediate concerns. Supports identified.",
}


def build_participant(
    participant_id: str,
    referral: dict,
    *,
    intake: dict | None = None,
    report: dict | None = None,
    privacy: dict | None = None,
) -> None:
    folder = participant_folder(participant_id)
    if folder.exists():
        shutil.rmtree(folder)
    folder.mkdir(parents=True)
    regenerate_participant_documents(folder, referral, intake, report, privacy)


def build_inbox_attachment() -> None:
    INBOX.mkdir(parents=True, exist_ok=True)
    fill_referral_form(DANIEL, INBOX / "Daniel-Rain-Referral-2026.docx")


def _record(pid: str, **fields) -> dict:
    base = {"id": pid, **fields}
    return base


MARIA_PRIVACY = {
    "participant_name": "Maria Whiteduck",
    "notification_date": "2026-06-10",
    "participant_understands": True,
    "participant_signature": "Maria Whiteduck",
    "worker_name": "Support Worker B",
    "worker_signature": "Support Worker B",
}

MARIA_REPORT = {
    "participant": "Maria Whiteduck",
    "referral_id": "ORC-2026-0003",
    "report_date": "2026-06-23",
    "worker": "Support Worker B",
    "prepared_by": "Support Worker B",
    "referrer": "Sarah Mitchell (Parole Officer)",
    "services": {
        "Housing": {
            "date": "2026-06-10",
            "notes": "Temporary housing placement; subsidized housing wait list.",
        },
        "Income": {
            "date": "2026-06-17",
            "notes": "AISH application in progress; documentation gaps for reinstatement.",
        },
        "Mental Health": {
            "date": "2026-06-10",
            "notes": "Counselling referral pending community intake.",
        },
        "Substance Use": {
            "date": "2026-06-17",
            "notes": "Weekly AA meeting attendance; community triggers discussed.",
        },
        "Cultural Connections": {
            "date": "2026-06-17",
            "notes": "Elder circle referral pending schedule.",
        },
        "Others": {
            "date": "2026-06-23",
            "notes": "Referrer requested update. No immediate safety concerns; safety planning reviewed.",
        },
    },
}


def seed_state_json() -> None:
    state = {
        "nextNum": 4,
        "inbox": [
            {
                "id": "mail-1",
                "processed": False,
                "from": "Marcus Okemaw <community.program@gov.ab.ca>",
                "date": "2026-06-22 09:14",
                "subject": "Referral — Daniel Rain — Otipaymsowin Reintegration Centre",
                "body": (
                    "Please find attached the completed referral and consent for Daniel Rain (preferred name Dan).\n\n"
                    "Release: Day Parole, effective 2026-06-15.\n"
                    "Priority areas: Income, Basic Needs, ID Assistance.\n\n"
                    "Contact me if you need anything further.\n\nMarcus Okemaw\nCommunity Program Worker"
                ),
                "attachment": "Inbox/Daniel-Rain-Referral-2026.docx",
            }
        ],
        "referrals": {
            "ORC-2026-0001": {
                **_record(
                    "ORC-2026-0001",
                    dateReceived="2026-06-17",
                    status="Intake Scheduled",
                    assignedWorker="Support Worker A",
                    intakeDate="2026-06-27",
                    statusUpdatedAt="2026-06-17T11:00:00",
                    statusUpdatedBy="Admin Assistant",
                    legalFirst="James",
                    legalLast="Cardinal",
                    preferredName="Jamie",
                    phone="780-555-0142",
                    releaseStatus="Full Parole",
                    priorityServices=["Housing", "Employment", "Mental Health"],
                    referrerName="Sarah Mitchell (Parole Officer)",
                    adminNotes="Referral complete — intake scheduled",
                    reportBackRequested=False,
                ),
                "referralForm": JAMES,
                "intakeForm": empty_intake_form("James Cardinal", "2026-06-27"),
                "privacyForm": empty_privacy_notification("James Cardinal"),
                "reportBack": empty_report_back("James Cardinal", "ORC-2026-0001"),
            },
            "ORC-2026-0003": {
                **_record(
                    "ORC-2026-0003",
                    dateReceived="2026-06-10",
                    status="Active",
                    assignedWorker="Support Worker B",
                    intakeDate="2026-06-10",
                    enrollmentDate="2026-06-10",
                    statusUpdatedAt="2026-06-10T14:30:00",
                    statusUpdatedBy="Support Worker B",
                    legalFirst="Maria",
                    legalLast="Whiteduck",
                    preferredName="Maria",
                    phone="780-555-0165",
                    releaseStatus="Full Parole",
                    priorityServices=["Housing", "Cultural Connection", "Mental Health"],
                    referrerName="Sarah Mitchell (Parole Officer)",
                    adminNotes="Report back requested 2026-06-18",
                    reportBackRequested=True,
                    lastContact="2026-06-17",
                    nextAppt="2026-06-24",
                ),
                "referralForm": MARIA,
                "intakeForm": MARIA_INTAKE,
                "privacyForm": MARIA_PRIVACY,
                "reportBack": MARIA_REPORT,
            },
        },
        "meetings": [
            {
                "participantId": "ORC-2026-0003",
                "date": "2026-06-10",
                "worker": "Support Worker B",
                "type": "Intake",
                "summary": "Initial intake completed. Housing identified as top priority. Referred to cultural programming.",
                "domainsUpdated": ["Housing", "Mental Health", "Cultural Connection"],
                "suicideCheck": "Yes",
                "nextSteps": "Follow up on housing application; schedule Elder circle",
                "nextAppt": "2026-06-17",
            },
            {
                "participantId": "ORC-2026-0003",
                "date": "2026-06-17",
                "worker": "Support Worker B",
                "type": "Follow-up",
                "summary": "Checked housing status — on wait list. Discussed budgeting. Connected to AA meeting.",
                "domainsUpdated": ["Housing", "Income", "Substance Use"],
                "suicideCheck": "No",
                "nextSteps": "Prepare report back for referrer",
                "nextAppt": "2026-06-24",
            },
        ],
        "statusLog": seed_status_log(),
        "formChangeLog": seed_form_change_log(),
    }
    (DEMO_DATA / "state.json").write_text(json.dumps(state, indent=2), encoding="utf-8")
    write_sharepoint_sync_files(state, DEMO_DATA)


def main() -> None:
    if DEMO_DATA.exists():
        shutil.rmtree(DEMO_DATA)
    DEMO_DATA.mkdir()

    build_participant("ORC-2026-0001", JAMES)
    build_participant(
        "ORC-2026-0003",
        MARIA,
        intake=MARIA_INTAKE,
        report=MARIA_REPORT,
        privacy=MARIA_PRIVACY,
    )
    build_inbox_attachment()
    seed_state_json()
    print(f"Demo data written to {DEMO_DATA}")
    print("  Participants/ORC-2026-0001/ — referral-application.docx, signed-referral.pdf")
    print("  Participants/ORC-2026-0003/ — referral + intake + privacy + parole report back")
    print("  Inbox/Daniel-Rain-Referral-2026.docx — unprocessed referral attachment")


if __name__ == "__main__":
    main()
