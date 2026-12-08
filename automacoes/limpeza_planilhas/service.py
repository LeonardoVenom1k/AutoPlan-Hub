"""Regras de limpeza das planilhas diárias de Logística."""
from __future__ import annotations

import json
import os
import re
import unicodedata
import shutil
from dataclasses import dataclass
from datetime import date, datetime, timedelta
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Border, Font, PatternFill, Side
from openpyxl.worksheet.filters import CustomFilter, CustomFilters, FilterColumn

from automacoes.lembretes.service import make_event


OUTPUT_HEADERS = (
    'Id contrato', 'Cliente', 'Técnico', 'Prestador de Serviço do Técnico',
    'Tipo visita', 'Etapa Visita', 'Status', 'Observações', 'Informações',
    'Motivo Cancelamento da Visita', 'Data Inicio', 'Data Fim',
    'Data Visita Inicio', 'Data Visita Fim', 'Placa', 'Frota',
)

SOURCE_ALIASES = {
    'Id contrato': ('id contrato',),
    'Cliente': ('cliente',),
    'Técnico': ('tecnico', 'tcnico'),
    'Prestador de Serviço do Técnico': (
        'prestador de servico do tecnico', 'prestador de servio do tcnico'),
    'Tipo visita': ('tipo de visita', 'tipo visita'),
    'Etapa Visita': ('etapa da visita', 'etapa visita'),
    'Motivo Cancelamento da Visita': ('motivo cancelamento da visita',),
    'Data Inicio': ('data inicio previsao', 'data inicio'),
    'Data Fim': ('data fim previsao', 'data fim'),
    'Data Visita Inicio': ('data visita inicio',),
    'Data Visita Fim': ('data visita fim',),
    'Placa': ('identificador placa', 'placa'),
    'Frota': ('frota',),
}

YELLOW_TECHNICIANS = (
    'CARLOS SILVA - MAXTRACK', 'LOBOS SERVICOS', 'ABEL CAVALCANTE TORRES',
    'RONDOLINK RASTREADORES', 'WESLEY SOUZA - TRACKING RASTREADORES',
    'TRAKING RASTREADORES - SINOP MT', 'LUIS HENRIQUE PEIXOTO FRANCHINI',
    'HENRIQUE SANTOS - MAXTRACK',
)
YELLOW_PROVIDERS = (
    '59.222.433 LARYSSA DE ARAUJO MACIEL', 'M. JR SOLUCOES LTDA',
    '51.469.403 ESLEY FLAVIO SANTANA DOS SANTOS', 'RASTROTECH BRASIL',
    'ABSOLUTE SEGURANCA E TECNOLOGIA',
    'VDS MONITORAMENTO DE CAMERAS VEICULARES E TACOGRAFOS',
    '50.395.222 RONALDO DOS SANTOS CAVALCANTE',
    '57.216.888 VITORIO AUGUSTO NAPOLES DE MATOS',
    '31.090.278 THIAGO ROCHA DE MELO',
)


@dataclass(frozen=True)
class CleanupResult:
    output_path: Path
    records: int
    yellow_rows: int
    cancelled_rows: int
    completed_rows: int
    in_progress_rows: int
    manager_rows: int
    initially_visible: int
    unplated_rows: int = 0
    reminder_events: tuple[dict, ...] = ()


@dataclass
class CleanupPreferences:
    output_name: str = 'Planilha Logística Limpa.xlsx'
    ms_technicians: tuple[str, ...] = YELLOW_TECHNICIANS
    ms_providers: tuple[str, ...] = YELLOW_PROVIDERS


def preferences_path() -> Path:
    base = Path(os.environ.get('LOCALAPPDATA') or os.environ.get('APPDATA') or Path.home())
    return base / 'AutoPlan Hub' / 'limpeza_planilhas.json'


def load_preferences(path: Path | None = None) -> CleanupPreferences:
    target = path or preferences_path()
    if not target.is_file():
        return CleanupPreferences()
    try:
        payload = json.loads(target.read_text(encoding='utf-8'))
        value = str(payload.get('output_name') or '').strip()
        technicians = payload.get('ms_technicians', YELLOW_TECHNICIANS)
        if not isinstance(technicians, list):
            technicians = list(YELLOW_TECHNICIANS)
        technicians = tuple(str(item).strip() for item in technicians if str(item).strip())
        providers = payload.get('ms_providers', YELLOW_PROVIDERS)
        if not isinstance(providers, list):
            providers = list(YELLOW_PROVIDERS)
        providers = tuple(str(item).strip() for item in providers if str(item).strip())
        return CleanupPreferences(
            value or CleanupPreferences().output_name,
            _combined_rules(YELLOW_TECHNICIANS, technicians),
            _combined_rules(YELLOW_PROVIDERS, providers),
        )
    except (OSError, ValueError, TypeError):
        return CleanupPreferences()


def save_preferences(preferences: CleanupPreferences,
                     path: Path | None = None) -> Path:
    target = path or preferences_path()
    target.parent.mkdir(parents=True, exist_ok=True)
    temporary = target.with_suffix('.tmp')
    temporary.write_text(
        json.dumps({
            'output_name': preferences.output_name,
            'ms_technicians': list(_combined_rules(
                YELLOW_TECHNICIANS, preferences.ms_technicians)),
            'ms_providers': list(_combined_rules(
                YELLOW_PROVIDERS, preferences.ms_providers)),
        }, ensure_ascii=False, indent=2),
        encoding='utf-8',
    )
    temporary.replace(target)
    return target


def export_preferences(destination: str | Path,
                       preferences: CleanupPreferences | None = None) -> Path:
    """Baixa uma cópia portátil do cadastro de técnicos e prestadores MS."""
    source = save_preferences(preferences or load_preferences())
    destination = Path(destination)
    destination.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(source, destination)
    return destination


def import_preferences(source: str | Path) -> CleanupPreferences:
    """Valida e guarda um cadastro importado no diretório padrão do aplicativo."""
    source = Path(source)
    if not source.is_file():
        raise FileNotFoundError('Selecione um arquivo de cadastro válido.')
    payload = json.loads(source.read_text(encoding='utf-8'))
    if not isinstance(payload, dict):
        raise ValueError('O arquivo selecionado não possui um cadastro válido.')
    technicians = payload.get('ms_technicians')
    providers = payload.get('ms_providers')
    if not isinstance(technicians, list) or not isinstance(providers, list):
        raise ValueError('O arquivo não contém as listas de técnicos e prestadores MS.')
    preferences = CleanupPreferences(
        normalized_output_name(payload.get('output_name') or CleanupPreferences().output_name),
        tuple(str(item).strip() for item in technicians if str(item).strip()),
        tuple(str(item).strip() for item in providers if str(item).strip()),
    )
    save_preferences(preferences)
    return load_preferences()


def normalized_output_name(value: str) -> str:
    name = Path(str(value or '').strip()).name
    if not name:
        raise ValueError('Informe o nome da planilha limpa.')
    if any(character in name for character in '<>:"/\\|?*'):
        raise ValueError('O nome da planilha contém caracteres inválidos.')
    if not name.casefold().endswith('.xlsx'):
        name += '.xlsx'
    return name


def available_output_path(destination: str | Path) -> Path:
    """Retorna um caminho livre sem substituir arquivos já existentes."""
    destination = Path(destination)
    if not destination.exists():
        return destination
    stem = destination.stem
    suffix = destination.suffix
    sequence = 2
    while True:
        candidate = destination.with_name(f'{stem} ({sequence}){suffix}')
        if not candidate.exists():
            return candidate
        sequence += 1


def _normalized(value: object) -> str:
    text = str(value or '').replace('\ufffd', '')
    text = unicodedata.normalize('NFKD', text)
    text = ''.join(char for char in text if not unicodedata.combining(char))
    return re.sub(r'[^A-Za-z0-9]+', ' ', text).strip().casefold()


def _find_header(sheet) -> tuple[int, dict[str, int]]:
    aliases = {key: {_normalized(item) for item in values}
               for key, values in SOURCE_ALIASES.items()}
    best = (0, {})
    for row in range(1, min(sheet.max_row, 20) + 1):
        found = {}
        for column in range(1, sheet.max_column + 1):
            current = _normalized(sheet.cell(row, column).value)
            for target, options in aliases.items():
                if current in options and target not in found:
                    found[target] = column
                    break
        if len(found) > len(best[1]):
            best = (row, found)
    missing = [name for name in SOURCE_ALIASES if name not in best[1]]
    if missing:
        raise ValueError('Não foi possível localizar as colunas: ' + ', '.join(missing))
    return best


def _contains_any(text: str, values: tuple[str, ...]) -> bool:
    return any(_normalized(value) in text for value in values)


def _combined_rules(defaults: tuple[str, ...], custom: tuple[str, ...]) -> tuple[str, ...]:
    """Mantém as regras aprovadas do macro e acrescenta os nomes cadastrados."""
    combined = []
    seen = set()
    for value in (*defaults, *custom):
        key = _normalized(value)
        if key and key not in seen:
            seen.add(key)
            combined.append(value)
    return tuple(combined)


def _is_yellow(client: object, technician: object, provider: object,
               yellow_technicians: tuple[str, ...] = YELLOW_TECHNICIANS,
               yellow_providers: tuple[str, ...] = YELLOW_PROVIDERS) -> bool:
    client_text = _normalized(client)
    tech_text = _normalized(technician)
    provider_text = _normalized(provider)
    yellow_technicians = _combined_rules(YELLOW_TECHNICIANS, yellow_technicians)
    yellow_providers = _combined_rules(YELLOW_PROVIDERS, yellow_providers)
    states = ('/mt', '/ mt', '/ms', '/ ms', '- mt', '- ms', '/ro', '/ ro',
              '- ro', '- am', '/am', '/ am')
    yellow = any(item in str(provider or '').casefold() for item in states)
    yellow = yellow or _contains_any(tech_text, yellow_technicians)
    yellow = yellow or 'suzano ms' in client_text
    yellow = yellow or _contains_any(provider_text, yellow_providers)
    if 'ameri rast' in tech_text or 'americana sp' in provider_text:
        return False
    return yellow


def _sort_key(row: list[object]):
    value = row[10]
    if isinstance(value, datetime):
        return (0, value)
    if isinstance(value, date):
        return (0, datetime.combine(value, datetime.min.time()))
    return (1, datetime.max)


def clean_logistics(source: str | Path, destination: str | Path,
                    filter_day: date | None = None,
                    yellow_technicians: tuple[str, ...] = YELLOW_TECHNICIANS,
                    yellow_providers: tuple[str, ...] = YELLOW_PROVIDERS,
                    unplated_records: tuple[dict, ...] | list[dict] = ()) -> CleanupResult:
    source_path = Path(source)
    destination_path = Path(destination)
    if not source_path.is_file():
        raise FileNotFoundError('Selecione uma planilha de origem válida.')
    if source_path.resolve() == destination_path.resolve():
        raise ValueError('A planilha limpa deve ser salva em um arquivo diferente do original.')
    destination_path = available_output_path(destination_path)

    workbook = load_workbook(source_path, data_only=False, read_only=False)
    source_sheet = workbook.active
    header_row, columns = _find_header(source_sheet)

    rows = []
    for row_index in range(header_row + 1, source_sheet.max_row + 1):
        row = [None] * len(OUTPUT_HEADERS)
        for output_index, header in enumerate(OUTPUT_HEADERS):
            source_column = columns.get(header)
            if source_column:
                row[output_index] = source_sheet.cell(row_index, source_column).value
        if any(value not in (None, '') for value in row):
            rows.append(row)
    selected_day = filter_day or date.today()
    imported_unplated = 0
    existing_unplated = {
        (_normalized(row[1]), _normalized(row[2]), row[10], _normalized(row[8]))
        for row in rows if _normalized(row[7]) == 'agendamento sem placa'
    }
    for record in unplated_records:
        appointment = record.get('appointment')
        if not isinstance(appointment, datetime) or appointment.date() != selected_day:
            continue
        key = (_normalized(record.get('client')), _normalized(record.get('technician')),
               appointment, _normalized(record.get('details')))
        if key in existing_unplated:
            continue
        existing_unplated.add(key)
        row = [None] * len(OUTPUT_HEADERS)
        row[1] = str(record.get('client') or '').strip()
        row[2] = str(record.get('technician') or '').strip()
        row[5] = 'Agendada'
        row[7] = 'Agendamento sem placa'
        row[8] = str(record.get('details') or '').strip()
        row[10] = appointment
        rows.append(row)
        imported_unplated += 1
    rows.sort(key=_sort_key)

    output = Workbook()
    sheet = output.active
    sheet.title = source_sheet.title
    sheet.append(list(OUTPUT_HEADERS))
    for row in rows:
        sheet.append(row)

    thin = Side(style='thin', color='000000')
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    fills = {
        'yellow': PatternFill('solid', fgColor='FFFF00'),
        'cancelled': PatternFill('solid', fgColor='FF0000'),
        'completed': PatternFill('solid', fgColor='92D050'),
        'progress': PatternFill('solid', fgColor='5B9BD5'),
        'manager': PatternFill('solid', fgColor='FFCCFF'),
    }
    counts = {'yellow': 0, 'cancelled': 0, 'completed': 0, 'progress': 0, 'manager': 0}
    reminder_events = []
    header_fill = PatternFill('solid', fgColor='4472C4')
    for cell in sheet[1]:
        cell.font = Font(bold=True, color='FFFFFF')
        cell.fill = header_fill
    for row_index, values in enumerate(rows, start=2):
        fill = None
        font_color = '000000'
        yellow_candidate = _is_yellow(
            values[1], values[2], values[3], yellow_technicians, yellow_providers,
        )
        if yellow_candidate:
            fill = fills['yellow']
        stage = _normalized(values[5])
        if stage == 'cancelada':
            fill = fills['cancelled']; font_color = 'FFFFFF'; counts['cancelled'] += 1
        elif stage == 'concluido':
            fill = fills['completed']; counts['completed'] += 1
        elif stage == 'em andamento':
            fill = fills['progress']; counts['progress'] += 1
        elif stage == 'aguardando acao gestor':
            fill = fills['manager']; counts['manager'] += 1
        elif yellow_candidate:
            counts['yellow'] += 1
            appointment = values[10]
            if isinstance(appointment, date) and not isinstance(appointment, datetime):
                appointment = datetime.combine(appointment, datetime.min.time())
            if isinstance(appointment, datetime):
                reminder_events.append(make_event(
                    # A planilha amarela usa o horário local de MT/MS.
                    # O computador opera em Brasília, uma hora à frente.
                    'amarelo', appointment + timedelta(hours=1), values[1], values[2],
                    details=values[3], identifier=values[0],
                ))
        for column in range(1, 17):
            cell = sheet.cell(row_index, column)
            cell.border = border
            cell.font = Font(color=font_color)
            if fill:
                cell.fill = fill
    for cell in sheet[1]:
        cell.border = border

    for column in range(11, 15):
        for row_index in range(2, sheet.max_row + 1):
            sheet.cell(row_index, column).number_format = 'dd/mm/yyyy hh:mm'

    widths = {'A': 7.11, 'B': 19, 'C': 28.44, 'D': 36.33, 'E': 11, 'F': 8.67,
              'G': 6, 'H': 5, 'I': 5, 'J': 5, 'L': 11, 'M': 17.55, 'N': 6}
    for column, width in widths.items():
        sheet.column_dimensions[column].width = width
    for column in ('K', 'O', 'P'):
        longest = max((len(str(sheet.cell(row, sheet[column + '1'].column).value or ''))
                       for row in range(1, sheet.max_row + 1)), default=10)
        sheet.column_dimensions[column].width = min(max(longest + 2, 10), 24)

    last_row = max(sheet.max_row, 1)
    sheet.auto_filter.ref = f'A1:P{last_row}'
    day_start = datetime.combine(selected_day, datetime.min.time())
    excel_serial = (day_start - datetime(1899, 12, 30)).days
    sheet.auto_filter.filterColumn.append(FilterColumn(
        colId=10,
        customFilters=CustomFilters(customFilter=[
            CustomFilter(operator='greaterThanOrEqual', val=str(excel_serial)),
            CustomFilter(operator='lessThan', val=str(excel_serial + 1)),
        ], _and=True),
    ))
    sheet.auto_filter.filterColumn.append(FilterColumn(
        colId=1,
        customFilters=CustomFilters(customFilter=[
            CustomFilter(operator='notEqual', val='*SPTrans*'),
        ]),
    ))
    visible = 0
    for row_index, values in enumerate(rows, start=2):
        start = values[10]
        start_day = start.date() if isinstance(start, datetime) else start
        show = start_day == selected_day and 'sptrans' not in _normalized(values[1])
        # O XLSX guarda o resultado atual do AutoFiltro por meio das linhas
        # ocultas. filterMode informa ao Excel que elas pertencem ao filtro,
        # permitindo que sejam recalculadas quando o usuário mudar a seleção.
        sheet.row_dimensions[row_index].hidden = not show
        visible += int(show)
    sheet.sheet_properties.filterMode = True

    sheet.sheet_view.showGridLines = True
    sheet.freeze_panes = 'A2'
    output.calculation.fullCalcOnLoad = True
    output.calculation.forceFullCalc = True
    output.calculation.iterate = True
    output.calculation.iterateCount = 100
    output.calculation.iterateDelta = 0.001
    destination_path.parent.mkdir(parents=True, exist_ok=True)
    output.save(destination_path)
    return CleanupResult(destination_path, len(rows), counts['yellow'], counts['cancelled'],
                         counts['completed'], counts['progress'], counts['manager'], visible,
                         imported_unplated, tuple(reminder_events))
