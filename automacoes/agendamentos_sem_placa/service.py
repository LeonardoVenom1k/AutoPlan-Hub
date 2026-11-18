"""Leitura das confirmações e atualização segura do controle sem placa."""
from __future__ import annotations

import json
import os
import re
import shutil
import unicodedata
import zipfile
from copy import copy
from dataclasses import dataclass
from datetime import date, datetime, time, timedelta
from pathlib import Path

from openpyxl import load_workbook
from openpyxl import Workbook
from openpyxl.styles import Border, Font, PatternFill, Side


CONFIG_DIR = Path(os.environ.get('APPDATA', Path.home())) / 'AutoPlan Hub'
CONFIG_FILE = CONFIG_DIR / 'agendamentos-sem-placa.json'
YELLOW_FILL = PatternFill(fill_type='solid', fgColor='FFFF00')
DATE_TOKEN = re.compile(r'(?<!\d)(\d{1,2}/\d{1,2}(?:/\d{2,4})?)(?!\d)')
TIME_TOKEN = re.compile(r'(?<!\d)(\d{1,2})\s*[:hH]\s*(\d{2})(?!\d)')


@dataclass(frozen=True, order=True)
class Appointment:
    day: date
    hour: time
    client: str
    technician: str


@dataclass(frozen=True)
class ParseResult:
    appointments: tuple[Appointment, ...]
    ignored_old: int
    warnings: tuple[str, ...]


@dataclass(frozen=True)
class UpdateResult:
    added: int
    duplicates: int
    ignored_old: int
    backup: Path | None
    warnings: tuple[str, ...]


def load_config() -> dict:
    default = {
        'whatsapp_mode': 'desktop', 'workbook': '', 'mode': 'create',
    }
    try:
        stored = json.loads(CONFIG_FILE.read_text(encoding='utf-8'))
        default.update({key: stored[key] for key in default if key in stored})
    except (OSError, ValueError, TypeError):
        pass
    return default


def save_config(config: dict) -> None:
    CONFIG_DIR.mkdir(parents=True, exist_ok=True)
    CONFIG_FILE.write_text(json.dumps(config, ensure_ascii=False, indent=2), encoding='utf-8')


def _decode_chat(raw: bytes) -> str:
    for encoding in ('utf-8-sig', 'utf-8', 'cp1252'):
        try:
            return raw.decode(encoding)
        except UnicodeDecodeError:
            continue
    raise ValueError('Não foi possível identificar a codificação da conversa exportada.')


def read_exported_chat(path: str | Path) -> str:
    """Lê um TXT ou o arquivo de conversa contido no ZIP exportado pelo WhatsApp."""
    source = Path(path)
    if source.suffix.lower() == '.txt':
        return _decode_chat(source.read_bytes())
    if source.suffix.lower() != '.zip':
        raise ValueError('Selecione uma conversa exportada em TXT ou ZIP.')
    with zipfile.ZipFile(source) as archive:
        text_files = [name for name in archive.namelist()
                      if name.lower().endswith('.txt') and not name.endswith('/')]
        if not text_files:
            raise ValueError('O ZIP não contém um arquivo TXT de conversa.')
        preferred = next((name for name in text_files
                          if Path(name).name.casefold() in {'_chat.txt', 'conversa.txt'}), text_files[0])
        return _decode_chat(archive.read(preferred))


def delete_exported_chat(path: str | Path) -> None:
    """Apaga somente o TXT/ZIP selecionado, após a planilha ser concluída."""
    source = Path(path)
    if source.suffix.lower() not in {'.txt', '.zip'}:
        raise ValueError('Por segurança, somente a conversa TXT ou ZIP pode ser apagada.')
    source.unlink()


def _clean_text(value: str) -> str:
    return re.sub(r'\s+', ' ', value.replace('\u00a0', ' ')).strip(' -\t')


def _normalized(value: object) -> str:
    text = unicodedata.normalize('NFKD', str(value or ''))
    text = ''.join(char for char in text if not unicodedata.combining(char))
    return re.sub(r'\s+', ' ', text).strip().casefold()


def _field(block: str, names: tuple[str, ...]) -> str:
    alternatives = '|'.join(re.escape(name) for name in names)
    match = re.search(rf'(?im)^\s*(?:{alternatives})\s*:\s*(.*?)\s*$', block)
    return _clean_text(match.group(1)) if match else ''


def _parse_date(token: str, year_hint: int) -> date:
    parts = [int(part) for part in token.split('/')]
    if len(parts) == 2:
        parts.append(year_hint)
    elif parts[2] < 100:
        parts[2] += 2000
    return date(parts[2], parts[1], parts[0])


def _parse_time(text: str, default: time = time(9, 0)) -> time:
    matches = list(TIME_TOKEN.finditer(text))
    if not matches:
        return default
    hour, minute = (int(value) for value in matches[-1].groups())
    return time(hour, minute)


def _expand_line_dates(text: str, year_hint: int, default_hour: time) -> list[tuple[date, time]]:
    tokens = DATE_TOKEN.findall(text)
    if not tokens:
        return []
    start = _parse_date(tokens[0], year_hint)
    hour = _parse_time(text, default_hour)
    if len(tokens) >= 2 and re.search(r'\b(?:ate|até)\b', _normalized(text)):
        end = _parse_date(tokens[1], start.year)
        if len(tokens[1].split('/')) == 2 and end < start:
            end = date(start.year + 1, end.month, end.day)
        if end < start:
            raise ValueError(f'Período inválido: {tokens[0]} até {tokens[1]}.')
        return [(start + timedelta(days=offset), hour)
                for offset in range((end - start).days + 1)]
    return [(start, hour)]


def _message_blocks(text: str) -> list[str]:
    cleaned = text.replace('\r\n', '\n').replace('\r', '\n').replace('\u00a0', ' ')
    blocks = re.split(r'(?i)CONFIRMA[CÇ][AÃ]O\s+DE\s+AGENDAMENTO', cleaned)
    return [block.strip() for block in blocks if DATE_TOKEN.search(block)]


def parse_confirmations(text: str, cutoff: date | None = None) -> ParseResult:
    """Converte uma ou mais confirmações copiadas/exportadas em registros únicos."""
    cutoff = cutoff or date.today()
    records: set[Appointment] = set()
    ignored_records: set[Appointment] = set()
    warnings: list[str] = []

    for position, block in enumerate(_message_blocks(text), start=1):
        client = _field(block, ('Empresa', 'Cliente'))
        technician = _field(block, ('Equipe técnica', 'Equipe tecnica'))
        if not client or not technician:
            missing = 'cliente/empresa' if not client else 'equipe técnica'
            warnings.append(f'Confirmação {position}: {missing} não identificado.')
            continue

        complete_years = [
            _parse_date(token, cutoff.year).year
            for token in DATE_TOKEN.findall(block)
            if len(token.split('/')) == 3
        ]
        year_hint = complete_years[0] if complete_years else cutoff.year
        date_lines = re.findall(r'(?im)^\s*Data\s+e\s+hor[aá]rio\s*:\s*(.*?)\s*$', block)
        default_hour = time(9, 0)
        dated: list[tuple[date, time]] = []
        for line in date_lines:
            expanded = _expand_line_dates(line, year_hint, default_hour)
            if expanded:
                default_hour = expanded[0][1]
                dated.extend(expanded)

        schedule_lines = re.findall(
            r'(?im)^\s*\d+\s*-\s*(\d{1,2}/\d{1,2}(?:/\d{2,4})?)\s*-.*$', block)
        for token in schedule_lines:
            dated.append((_parse_date(token, year_hint), default_hour))

        if not dated:
            warnings.append(f'Confirmação {position}: nenhuma data foi identificada.')
            continue

        for day, hour in dated:
            appointment = Appointment(day, hour, client, technician)
            if day < cutoff:
                ignored_records.add(appointment)
                continue
            records.add(appointment)

    return ParseResult(tuple(sorted(records)), len(ignored_records), tuple(warnings))


def _cell_date(value: object) -> date | None:
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    return None


def _cell_time(value: object) -> time | None:
    if isinstance(value, datetime):
        return value.time().replace(second=0, microsecond=0)
    if isinstance(value, time):
        return value.replace(second=0, microsecond=0)
    return None


def _key(day: date, hour: time, client: object, technician: object) -> tuple:
    return day, hour.replace(second=0, microsecond=0), _normalized(client), _normalized(technician)


def _technicians_match(first: str, second: str) -> bool:
    if first == second:
        return True
    return min(len(first), len(second)) >= 5 and (first in second or second in first)


def update_workbook(path: str | Path, parsed: ParseResult, yellow: bool = False) -> UpdateResult:
    """Acrescenta somente registros inéditos e mantém intactas as linhas existentes."""
    workbook_path = Path(path)
    if not workbook_path.is_file():
        raise FileNotFoundError('Selecione uma planilha de controle válida.')
    if workbook_path.suffix.lower() not in {'.xlsx', '.xlsm'}:
        raise ValueError('A planilha de controle deve estar no formato XLSX ou XLSM.')

    keep_vba = workbook_path.suffix.lower() == '.xlsm'
    workbook = load_workbook(workbook_path, keep_vba=keep_vba)
    sheet = workbook.active
    if sheet.max_column < 4:
        raise ValueError('A planilha deve ter as colunas Data, Horário, Cliente e Técnico.')

    existing: dict[tuple, list[str]] = {}
    for row in range(2, sheet.max_row + 1):
        day = _cell_date(sheet.cell(row, 1).value)
        hour = _cell_time(sheet.cell(row, 2).value)
        if day and hour:
            item_key = _key(day, hour, sheet.cell(row, 3).value, sheet.cell(row, 4).value)
            existing.setdefault(item_key[:3], []).append(item_key[3])

    template_row = 2 if sheet.max_row >= 2 else 1
    added = 0
    duplicates = 0
    for item in parsed.appointments:
        item_key = _key(item.day, item.hour, item.client, item.technician)
        if any(_technicians_match(item_key[3], technician)
               for technician in existing.get(item_key[:3], [])):
            duplicates += 1
            continue
        row = sheet.max_row + 1
        for column in range(1, 5):
            source = sheet.cell(template_row, column)
            target = sheet.cell(row, column)
            if source.has_style:
                target._style = copy(source._style)
            target.font = copy(source.font)
            target.border = copy(source.border)
            target.alignment = copy(source.alignment)
            target.protection = copy(source.protection)
        sheet.cell(row, 1).value = item.day
        sheet.cell(row, 1).number_format = 'dd/mm/yyyy'
        sheet.cell(row, 2).value = item.hour
        sheet.cell(row, 2).number_format = 'hh:mm'
        sheet.cell(row, 3).value = item.client
        sheet.cell(row, 4).value = item.technician
        if yellow:
            for column in range(1, 5):
                sheet.cell(row, column).fill = copy(YELLOW_FILL)
        existing.setdefault(item_key[:3], []).append(item_key[3])
        added += 1

    stamp = datetime.now().strftime('%Y%m%d-%H%M%S')
    backup = workbook_path.with_name(f'{workbook_path.stem}.backup-{stamp}{workbook_path.suffix}')
    shutil.copy2(workbook_path, backup)
    temporary = workbook_path.with_name(f'.{workbook_path.stem}.atualizando{workbook_path.suffix}')
    try:
        workbook.save(temporary)
        os.replace(temporary, workbook_path)
    finally:
        temporary.unlink(missing_ok=True)

    return UpdateResult(added, duplicates, parsed.ignored_old, backup, parsed.warnings)


def create_workbook(path: str | Path, parsed: ParseResult, yellow: bool = False) -> UpdateResult:
    """Cria um novo controle no padrão Data, Horário, Cliente e Técnico."""
    workbook_path = Path(path)
    if workbook_path.suffix.lower() != '.xlsx':
        raise ValueError('A nova planilha deve ser salva no formato XLSX.')
    if workbook_path.exists():
        raise FileExistsError('O arquivo já existe. Escolha outro nome ou use o modo Atualizar.')
    if not parsed.appointments:
        raise ValueError('Nenhum agendamento válido foi encontrado para criar a planilha.')

    workbook = Workbook()
    sheet = workbook.active
    sheet.title = 'Plan1'
    sheet.append(['DATA', 'HORÁRIO', 'CLIENTE', 'TÉCNICO'])
    thin = Side(style='thin', color='000000')
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    for column in range(1, 5):
        cell = sheet.cell(1, column)
        cell.font = Font(name='Calibri', size=11, bold=True)
        cell.border = copy(border)
    sheet.column_dimensions['A'].width = 14.44
    sheet.column_dimensions['B'].width = 12
    sheet.column_dimensions['C'].width = 26.33
    sheet.column_dimensions['D'].width = 28

    for item in parsed.appointments:
        row = sheet.max_row + 1
        values = (item.day, item.hour, item.client, item.technician)
        for column, value in enumerate(values, start=1):
            cell = sheet.cell(row, column, value)
            cell.border = copy(border)
            cell.font = Font(name='Calibri', size=11)
            if yellow:
                cell.fill = copy(YELLOW_FILL)
        sheet.cell(row, 1).number_format = 'dd/mm/yyyy'
        sheet.cell(row, 2).number_format = 'hh:mm'

    sheet.auto_filter.ref = f'A1:D{sheet.max_row}'
    workbook_path.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(workbook_path)
    return UpdateResult(
        len(parsed.appointments), 0, parsed.ignored_old, None, parsed.warnings)
