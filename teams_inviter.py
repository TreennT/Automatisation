#!/usr/bin/env python3
"""Create Microsoft Teams meeting invitations from an Excel schedule."""
from __future__ import annotations

import argparse
import json
import logging
import re
import sys
from dataclasses import dataclass
from datetime import datetime, time
from typing import Iterable, List, Optional, Sequence, Tuple

import msal
import pandas as pd
import requests
from dateutil import parser as date_parser
from pandas import Timestamp
from zoneinfo import ZoneInfo


LOGGER = logging.getLogger(__name__)

DEFAULT_SCOPE = "Calendars.ReadWrite"
GRAPH_BASE_URL = "https://graph.microsoft.com/v1.0"


@dataclass
class MeetingSlot:
    """Represents a single meeting occurrence extracted from the spreadsheet."""

    subject: str
    start: datetime
    end: datetime
    attendees: Sequence[str]
    description: str


class ScheduleParsingError(RuntimeError):
    """Raised when the input schedule cannot be parsed."""


def _normalise_header(value: object) -> str:
    if isinstance(value, str):
        return value.strip()
    if isinstance(value, Timestamp):
        return value.strftime("%Y-%m-%d")
    return str(value)


def _detect_date_columns(headers: Iterable[str], skip: Sequence[str]) -> List[Tuple[str, datetime]]:
    date_columns: List[Tuple[str, datetime]] = []
    for header in headers:
        if header in skip:
            continue
        try:
            parsed = pd.to_datetime(header, dayfirst=True)
        except (ValueError, TypeError):
            continue
        if pd.isna(parsed):
            continue
        if isinstance(parsed, pd.DatetimeIndex):
            parsed = parsed[0]
        if isinstance(parsed, Timestamp):
            parsed_dt = parsed.to_pydatetime()
        elif isinstance(parsed, datetime):
            parsed_dt = parsed
        else:
            continue
        date_columns.append((header, parsed_dt))
    return date_columns


def _split_attendees(value: object) -> List[str]:
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return []
    if isinstance(value, str):
        candidates = re.split(r"[;,\n]+", value)
    elif isinstance(value, Iterable):
        candidates = list(value)
    else:
        candidates = [str(value)]
    cleaned = []
    for candidate in candidates:
        email = candidate.strip()
        if email:
            cleaned.append(email)
    return cleaned


def _parse_time_range(cell_value: object) -> Optional[Tuple[time, time, str]]:
    """Extract a (start_time, end_time, notes) tuple from the cell value."""
    if cell_value is None or (isinstance(cell_value, float) and pd.isna(cell_value)):
        return None
    if isinstance(cell_value, (int, float)):
        # Excel may provide a float representing time (fraction of a day)
        start_dt = datetime.fromordinal(datetime(1900, 1, 1).toordinal() - 2) + pd.to_timedelta(cell_value, unit="D")
        return start_dt.time(), (start_dt + pd.Timedelta(hours=1)).time(), ""
    text = str(cell_value).strip()
    if not text:
        return None

    # Attempt to extract start/end using common separators
    parts = re.split(r"\s*(?:-|–|to|au|à)\s*", text, maxsplit=1, flags=re.IGNORECASE)
    notes = ""
    try:
        if len(parts) == 2:
            start_candidate, end_candidate = parts
            start_dt = date_parser.parse(start_candidate)
            end_dt = date_parser.parse(end_candidate)
        else:
            # Only one time provided; treat the rest as notes
            start_dt = date_parser.parse(parts[0])
            end_dt = start_dt + pd.Timedelta(hours=1)
            notes = text
    except (ValueError, OverflowError) as exc:
        LOGGER.warning("Unable to parse time range '%s': %s", text, exc)
        return None

    if end_dt <= start_dt:
        end_dt += pd.Timedelta(days=1)

    notes = notes or (text if len(parts) != 2 else "")
    return start_dt.time(), end_dt.time(), notes


def load_schedule(
    excel_path: str,
    prefix: str,
    prefix_separator: str,
    timezone: ZoneInfo,
    topic_column: str,
    participant_column: str,
    estimated_time_column: Optional[str],
) -> List[MeetingSlot]:
    df = pd.read_excel(excel_path)
    df.columns = [_normalise_header(col) for col in df.columns]

    if topic_column not in df.columns:
        raise ScheduleParsingError(f"Missing topic column '{topic_column}'.")
    if participant_column not in df.columns:
        raise ScheduleParsingError(f"Missing participant column '{participant_column}'.")

    skip_columns = {topic_column, participant_column}
    if estimated_time_column:
        skip_columns.add(estimated_time_column)

    date_columns = _detect_date_columns(df.columns, skip_columns)
    if not date_columns:
        raise ScheduleParsingError("No date columns detected in the spreadsheet header.")

    meetings: List[MeetingSlot] = []
    for _, row in df.iterrows():
        topic_raw = row.get(topic_column)
        if not isinstance(topic_raw, str) or not topic_raw.strip():
            LOGGER.debug("Skipping row without topic: %s", row)
            continue
        topic = topic_raw.strip()
        subject = f"{prefix}{prefix_separator if prefix else ''}{topic}".strip()
        attendees = _split_attendees(row.get(participant_column))
        if not attendees:
            LOGGER.warning("No attendees found for topic '%s', skipping.", topic)
            continue
        estimated_notes = ""
        if estimated_time_column and isinstance(row.get(estimated_time_column), str):
            estimated_notes = row[estimated_time_column].strip()

        for header, header_dt in date_columns:
            cell_value = row.get(header)
            time_range = _parse_time_range(cell_value)
            if time_range is None:
                continue
            start_time, end_time, notes = time_range
            meeting_start = datetime.combine(header_dt.date(), start_time, tzinfo=timezone)
            meeting_end = datetime.combine(header_dt.date(), end_time, tzinfo=timezone)
            description_parts = []
            if notes:
                description_parts.append(f"Détails créneau: {notes}")
            if estimated_notes:
                description_parts.append(f"Temps estimé: {estimated_notes}")
            description = "\n".join(description_parts)
            meetings.append(
                MeetingSlot(
                    subject=subject,
                    start=meeting_start,
                    end=meeting_end,
                    attendees=attendees,
                    description=description,
                )
            )
    return meetings


def authenticate_with_device_code(client_id: str, tenant: str, scopes: Sequence[str]) -> str:
    authority = f"https://login.microsoftonline.com/{tenant}" if tenant else "https://login.microsoftonline.com/common"
    app = msal.PublicClientApplication(client_id, authority=authority)
    flow = app.initiate_device_flow(scopes=list(scopes))
    if "user_code" not in flow:
        raise RuntimeError("Device flow initiation failed. Check client ID and tenant configuration.")
    print(flow["message"])
    sys.stdout.flush()
    result = app.acquire_token_by_device_flow(flow)
    if "access_token" not in result:
        raise RuntimeError(f"Authentication failed: {result.get('error_description', result)}")
    return result["access_token"]


def create_event(session: requests.Session, meeting: MeetingSlot, timezone: str, dry_run: bool) -> Optional[str]:
    attendees_payload = [
        {
            "emailAddress": {"address": email},
            "type": "required",
        }
        for email in meeting.attendees
    ]
    payload = {
        "subject": meeting.subject,
        "body": {
            "contentType": "Text",
            "content": meeting.description or ""
        },
        "start": {
            "dateTime": meeting.start.isoformat(),
            "timeZone": timezone,
        },
        "end": {
            "dateTime": meeting.end.isoformat(),
            "timeZone": timezone,
        },
        "location": {
            "displayName": "Microsoft Teams"
        },
        "attendees": attendees_payload,
        "allowNewTimeProposals": True,
        "isOnlineMeeting": True,
        "onlineMeetingProvider": "teamsForBusiness",
    }
    if dry_run:
        print(json.dumps(payload, indent=2, ensure_ascii=False))
        return None

    response = session.post(f"{GRAPH_BASE_URL}/me/events", json=payload)
    if response.status_code >= 300:
        raise RuntimeError(
            f"Failed to create event '{meeting.subject}': {response.status_code} {response.text}"
        )
    event = response.json()
    return event.get("onlineMeeting", {}).get("joinUrl")


def main(argv: Optional[Sequence[str]] = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("excel", help="Chemin vers le fichier Excel contenant le planning")
    parser.add_argument("--prefix", default="", help="Préfixe ajouté au sujet de la réunion")
    parser.add_argument(
        "--prefix-separator",
        default=" ",
        help="Séparateur entre le préfixe et le sujet (ignoré si pas de préfixe)",
    )
    parser.add_argument(
        "--timezone",
        default="Europe/Paris",
        help="Fuseau horaire IANA utilisé pour les réunions (ex: Europe/Paris)",
    )
    parser.add_argument("--client-id", required=True, help="Identifiant (client ID) de l'application Azure AD")
    parser.add_argument(
        "--tenant-id",
        default="common",
        help="Identifiant du tenant Azure AD (ou 'common' pour multi-tenant)",
    )
    parser.add_argument(
        "--scope",
        default=DEFAULT_SCOPE,
        help="Portée Microsoft Graph utilisée pour la connexion (défaut: Calendars.ReadWrite)",
    )
    parser.add_argument(
        "--topic-column",
        default="Topic",
        help="Nom de la colonne contenant le sujet de la réunion",
    )
    parser.add_argument(
        "--participant-column",
        default="Participants",
        help="Nom de la colonne contenant la liste des participants",
    )
    parser.add_argument(
        "--estimated-time-column",
        default="Estimated time",
        help="Nom de la colonne contenant le temps estimé (optionnel)",
    )
    parser.add_argument(
        "--dry-run",
        action="store_true",
        help="Affiche les événements qui seraient créés sans appeler Microsoft Graph",
    )
    parser.add_argument(
        "--verbose",
        action="store_true",
        help="Active les logs détaillés",
    )

    args = parser.parse_args(argv)

    logging.basicConfig(level=logging.DEBUG if args.verbose else logging.INFO)
    timezone = ZoneInfo(args.timezone)

    meetings = load_schedule(
        excel_path=args.excel,
        prefix=args.prefix,
        prefix_separator=args.prefix_separator,
        timezone=timezone,
        topic_column=args.topic_column,
        participant_column=args.participant_column,
        estimated_time_column=args.estimated_time_column,
    )

    if not meetings:
        LOGGER.warning("Aucune réunion à planifier.")
        return 0

    LOGGER.info("%d réunion(s) détectée(s).", len(meetings))

    if args.dry_run:
        LOGGER.info("Mode simulation activé : aucun événement ne sera créé.")
        for meeting in meetings:
            create_event(
                session=requests.Session(),
                meeting=meeting,
                timezone=args.timezone,
                dry_run=True,
            )
        return 0

    token = authenticate_with_device_code(args.client_id, args.tenant_id, [args.scope])
    session = requests.Session()
    session.headers.update({
        "Authorization": f"Bearer {token}",
        "Content-Type": "application/json",
    })

    for meeting in meetings:
        join_url = create_event(session, meeting, args.timezone, dry_run=False)
        if join_url:
            LOGGER.info("Réunion '%s' créée. Lien Teams: %s", meeting.subject, join_url)
        else:
            LOGGER.info("Réunion '%s' créée.", meeting.subject)

    return 0


if __name__ == "__main__":
    sys.exit(main())
