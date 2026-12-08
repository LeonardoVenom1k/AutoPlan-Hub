"""Persistência e leitura dos lembretes de atendimentos."""
from __future__ import annotations

import csv
import hashlib
import io
import json
import os
import re
import threading
from datetime import date, datetime, timedelta
from pathlib import Path
from urllib.parse import parse_qs, urlencode, urlparse
from urllib.request import Request, urlopen


_LOCK = threading.Lock()


def reminder_state_path() -> Path:
    base = Path(os.environ.get('LOCALAPPDATA') or os.environ.get('APPDATA') or Path.home())
    return base / 'AutoPlan Hub' / 'lembretes_operacionais.json'


def make_event(source: str, appointment: datetime, client: object,
               technician: object, details: object = '', identifier: object = '') -> dict:
    client_text = str(client or '').strip()
    technician_text = str(technician or '').strip()
    raw_key = '|'.join((source, appointment.isoformat(), str(identifier or ''),
                        client_text.casefold(), technician_text.casefold()))
    event_id = hashlib.sha256(raw_key.encode('utf-8')).hexdigest()[:24]
    return {
        'id': event_id,
        'source': source,
        'appointment_at': appointment.isoformat(),
        'remind_at': (appointment - timedelta(minutes=30)).isoformat(),
        'client': client_text or 'Cliente não informado',
        'technician': technician_text or 'Técnico não informado',
        'details': str(details or '').strip(),
        'status': 'pending',
    }


def _load_state(path: Path) -> dict:
    if not path.is_file():
        return {'events': [], 'notified': [], 'dismissed': []}
    try:
        value = json.loads(path.read_text(encoding='utf-8'))
        return {
            'events': value.get('events', []) if isinstance(value.get('events'), list) else [],
            'notified': value.get('notified', []) if isinstance(value.get('notified'), list) else [],
            'dismissed': value.get('dismissed', []) if isinstance(value.get('dismissed'), list) else [],
        }
    except (OSError, ValueError, TypeError):
        return {'events': [], 'notified': [], 'dismissed': []}


def _save_state(state: dict, path: Path) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    temporary = path.with_suffix('.tmp')
    temporary.write_text(json.dumps(state, ensure_ascii=False, indent=2), encoding='utf-8')
    temporary.replace(path)


def register_events(events: list[dict] | tuple[dict, ...], path: Path | None = None,
                    now: datetime | None = None) -> int:
    target = path or reminder_state_path()
    current = now or datetime.now()
    cutoff = current - timedelta(hours=2)
    with _LOCK:
        state = _load_state(target)
        indexed = {
            item.get('id'): item for item in state['events']
            if item.get('id') and _event_datetime(item, 'appointment_at') >= cutoff
        }
        before = len(indexed)
        dismissed = set(state['dismissed'])
        for event in events:
            event_id = event.get('id')
            if event_id and event_id not in dismissed and _event_datetime(event, 'appointment_at') >= cutoff:
                previous = indexed.get(event_id, {})
                event['status'] = previous.get('status', event.get('status', 'pending'))
                indexed[event_id] = event
        valid_ids = set(indexed)
        state['events'] = sorted(indexed.values(), key=lambda item: item['appointment_at'])
        state['notified'] = [item for item in state['notified'] if item in valid_ids]
        _save_state(state, target)
        return len(indexed) - before


def due_events(enabled_sources: set[str], path: Path | None = None,
               now: datetime | None = None) -> list[dict]:
    target = path or reminder_state_path()
    current = now or datetime.now()
    with _LOCK:
        state = _load_state(target)
    notified = set(state['notified'])
    due = []
    for event in state['events']:
        appointment = _event_datetime(event, 'appointment_at')
        reminder = _event_datetime(event, 'remind_at')
        if (event.get('status', 'pending') == 'pending'
                and event.get('source') in enabled_sources and event.get('id') not in notified
                and reminder <= current <= appointment + timedelta(minutes=15)):
            due.append(event)
    return sorted(due, key=lambda item: item['appointment_at'])


def mark_notified(events: list[dict], path: Path | None = None) -> None:
    target = path or reminder_state_path()
    with _LOCK:
        state = _load_state(target)
        notified = set(state['notified'])
        notified.update(item['id'] for item in events if item.get('id'))
        state['notified'] = sorted(notified)
        _save_state(state, target)


def list_events(day: date | None = None, path: Path | None = None) -> list[dict]:
    """Lista os eventos de um dia para conferência e gestão manual."""
    target = path or reminder_state_path()
    selected_day = day or datetime.now().date()
    with _LOCK:
        state = _load_state(target)
    return sorted(
        (item.copy() for item in state['events']
         if _event_datetime(item, 'appointment_at').date() == selected_day),
        key=lambda item: item.get('appointment_at', ''),
    )


def set_event_status(event_id: str, status: str, path: Path | None = None) -> bool:
    """Marca um atendimento como pendente, cobrado ou cancelado."""
    if status not in {'pending', 'charged', 'cancelled'}:
        raise ValueError('Situação de lembrete inválida.')
    target = path or reminder_state_path()
    changed = False
    with _LOCK:
        state = _load_state(target)
        for event in state['events']:
            if event.get('id') == event_id:
                event['status'] = status
                changed = True
                break
        if changed:
            if status == 'pending':
                state['notified'] = [item for item in state['notified'] if item != event_id]
            elif event_id not in state['notified']:
                state['notified'].append(event_id)
            _save_state(state, target)
    return changed


def remove_event(event_id: str, path: Path | None = None) -> bool:
    """Remove um atendimento da agenda local de lembretes."""
    target = path or reminder_state_path()
    with _LOCK:
        state = _load_state(target)
        before = len(state['events'])
        state['events'] = [item for item in state['events'] if item.get('id') != event_id]
        state['notified'] = [item for item in state['notified'] if item != event_id]
        if event_id not in state['dismissed']:
            state['dismissed'].append(event_id)
        changed = len(state['events']) != before
        if changed:
            _save_state(state, target)
        return changed


def _event_datetime(event: dict, field: str) -> datetime:
    try:
        return datetime.fromisoformat(str(event.get(field) or ''))
    except ValueError:
        return datetime.min


def google_sheet_csv_url(sheet_url: str) -> str:
    match = re.search(r'/spreadsheets/d/([^/]+)', sheet_url)
    if not match:
        raise ValueError('O link da planilha sem placa não é um Google Sheets válido.')
    parsed = urlparse(sheet_url)
    query = parse_qs(parsed.query)
    gid = (query.get('gid') or ['0'])[0]
    return (f'https://docs.google.com/spreadsheets/d/{match.group(1)}/export?'
            + urlencode({'format': 'csv', 'gid': gid}))


def fetch_unplated_rows(sheet_url: str, selected_day: date | None = None,
                         timeout: int = 20) -> list[dict]:
    """Lê somente as ordens sem placa da data solicitada."""
    target_day = selected_day or datetime.now().date()
    request = Request(google_sheet_csv_url(sheet_url), headers={
        'User-Agent': 'AutoPlan-Hub/1.0',
    })
    with urlopen(request, timeout=timeout) as response:
        content = response.read().decode('utf-8-sig')
    rows = csv.reader(io.StringIO(content))
    next(rows, None)
    events = []
    for row in rows:
        if len(row) < 4:
            continue
        appointment = _parse_appointment(row[0], row[1])
        if appointment is None or appointment.date() != target_day:
            continue
        details = row[4].strip() if len(row) > 4 else ''
        events.append({
            'appointment': appointment,
            'client': row[2].strip(),
            'technician': row[3].strip(),
            'details': details,
        })
    return events


def _parse_appointment(day_value: str, time_value: str) -> datetime | None:
    day_value = str(day_value or '').strip()
    time_value = str(time_value or '').strip()
    parsed_day = None
    for pattern in ('%d/%m/%Y', '%d/%m/%y'):
        try:
            parsed_day = datetime.strptime(day_value, pattern).date()
            break
        except ValueError:
            pass
    if parsed_day is None:
        return None
    parsed_time = None
    for pattern in ('%H:%M:%S', '%H:%M'):
        try:
            parsed_time = datetime.strptime(time_value, pattern).time()
            break
        except ValueError:
            pass
    if parsed_time is None:
        return None
    return datetime.combine(parsed_day, parsed_time)
