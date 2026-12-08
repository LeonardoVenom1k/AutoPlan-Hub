from datetime import date, datetime

from openpyxl import Workbook, load_workbook

from automacoes.limpeza_planilhas.service import (
    OUTPUT_HEADERS, CleanupPreferences, clean_logistics, load_preferences,
    available_output_path, export_preferences, import_preferences,
    normalized_output_name, save_preferences,
)


def test_cadastro_ms_pode_ser_baixado_e_importado(tmp_path, monkeypatch):
    monkeypatch.setenv('LOCALAPPDATA', str(tmp_path / 'local'))
    portable = tmp_path / 'tecnicos_ms.json'
    preferences = CleanupPreferences('Teste.xlsx', ('Técnico Novo',), ('Prestador Novo',))
    export_preferences(portable, preferences)
    imported = import_preferences(portable)
    assert 'Técnico Novo' in imported.ms_technicians
    assert 'Prestador Novo' in imported.ms_providers


def _source(path, header_row=4):
    workbook = Workbook()
    sheet = workbook.active
    headers = [
        'ID CONTRATO', 'CLIENTE', 'TÉCNICO', 'PRESTADOR DE SERVIÇO DO TÉCNICO',
        'TIPO DE VISITA', 'ETAPA DA VISITA', 'MOTIVO CANCELAMENTO DA VISITA',
        'DATA INICIO PREVISÃO', 'DATA FIM PREVISÃO', 'DATA VISITA INICIO',
        'DATA VISITA FIM', 'IDENTIFICADOR/PLACA', 'FROTA',
    ]
    for column, header in enumerate(headers, start=1):
        sheet.cell(header_row, column, header)
    rows = [
        [2, 'Cliente B', 'Técnico B', 'Prestador/MT', 'Manutenção', 'Em Andamento', '',
         datetime(2026, 10, 7, 10), datetime(2026, 10, 8), None, None, 'BBB2B22', 2],
        [1, 'Cliente A', 'Técnico A', 'Normal', 'Instalação', 'Concluído', '',
         datetime(2026, 10, 7, 8), datetime(2026, 10, 8), None, None, 'AAA1A11', 1],
        [3, 'SPTrans - Teste', 'Técnico C', 'Normal', 'Manutenção', 'Cancelada', '',
         datetime(2026, 10, 7, 9), datetime(2026, 10, 8), None, None, 'CCC3C33', 3],
    ]
    for row_index, values in enumerate(rows, start=header_row + 1):
        for column, value in enumerate(values, start=1):
            sheet.cell(row_index, column, value)
    workbook.save(path)


def test_logistics_cleanup_reorders_formats_and_preserves_all_rows(tmp_path):
    source = tmp_path / 'origem.xlsx'
    destination = tmp_path / 'limpa.xlsx'
    _source(source)

    result = clean_logistics(source, destination, date(2026, 10, 7))
    sheet = load_workbook(destination).active

    assert result.records == 3
    assert result.initially_visible == 2
    assert [cell.value for cell in sheet[1]] == list(OUTPUT_HEADERS)
    assert [sheet.cell(row, 1).value for row in range(2, 5)] == [1, 3, 2]
    assert sheet.max_column == 16
    assert sheet.auto_filter.ref == 'A1:P4'
    assert sheet.freeze_panes == 'A2'
    assert sheet['A1'].fill.fgColor.rgb == '004472C4'
    assert sheet['A1'].font.color.rgb == '00FFFFFF'
    assert sheet.sheet_properties.filterMode is True
    assert sheet.row_dimensions[3].hidden is True
    assert sheet['A2'].fill.fgColor.rgb == '0092D050'
    assert sheet['A3'].fill.fgColor.rgb == '00FF0000'
    assert sheet['A3'].font.color.rgb == '00FFFFFF'
    assert sheet['A4'].fill.fgColor.rgb == '005B9BD5'


def test_cleanup_accepts_already_clean_header_on_first_row(tmp_path):
    source = tmp_path / 'origem.xlsx'
    destination = tmp_path / 'limpa.xlsx'
    _source(source, header_row=1)

    result = clean_logistics(source, destination, date(2026, 10, 7))

    assert result.records == 3
    assert source.exists()


def test_cleanup_never_overwrites_source(tmp_path):
    source = tmp_path / 'origem.xlsx'
    _source(source)

    try:
        clean_logistics(source, source)
    except ValueError as exc:
        assert 'diferente do original' in str(exc)
    else:
        raise AssertionError('A origem não pode ser sobrescrita.')


def test_cleanup_numbers_output_instead_of_overwriting_existing_file(tmp_path):
    source = tmp_path / 'origem.xlsx'
    destination = tmp_path / 'Logística limpa.xlsx'
    _source(source)
    destination.write_text('arquivo anterior', encoding='utf-8')

    result = clean_logistics(source, destination, date(2026, 10, 7))

    assert destination.read_text(encoding='utf-8') == 'arquivo anterior'
    assert result.output_path == tmp_path / 'Logística limpa (2).xlsx'
    assert result.output_path.is_file()


def test_available_output_path_uses_next_free_number(tmp_path):
    destination = tmp_path / 'Logística limpa.xlsx'
    destination.touch()
    (tmp_path / 'Logística limpa (2).xlsx').touch()

    assert available_output_path(destination) == tmp_path / 'Logística limpa (3).xlsx'


def test_cleanup_saves_output_name_preference(tmp_path):
    path = tmp_path / 'limpeza.json'
    save_preferences(CleanupPreferences('Logística 02-12-2026.xlsx'), path)
    assert load_preferences(path).output_name == 'Logística 02-12-2026.xlsx'
    assert normalized_output_name('Logística 02-12-2026') == 'Logística 02-12-2026.xlsx'


def test_cleanup_saves_custom_ms_technicians(tmp_path):
    path = tmp_path / 'limpeza.json'
    preferences = CleanupPreferences(
        'Limpa.xlsx', ('Técnico Existente', 'Técnico Novo MS'),
        ('Prestador Existente', 'Prestador Novo MS'),
    )
    save_preferences(preferences, path)
    loaded = load_preferences(path)
    assert 'HENRIQUE SANTOS - MAXTRACK' in loaded.ms_technicians
    assert 'Técnico Novo MS' in loaded.ms_technicians
    assert 'ABSOLUTE SEGURANCA E TECNOLOGIA' in loaded.ms_providers
    assert 'Prestador Novo MS' in loaded.ms_providers


def test_cleanup_keeps_macro_yellow_rules_with_custom_lists(tmp_path):
    source = tmp_path / 'origem.xlsx'
    destination = tmp_path / 'limpa.xlsx'
    _source(source)
    workbook = load_workbook(source)
    sheet = workbook.active
    sheet.cell(5, 3, 'Henrique Santos - Maxtrack')
    sheet.cell(5, 4, 'ABSOLUTE SEGURANCA E TECNOLOGIA')
    sheet.cell(5, 6, 'Agendada')
    workbook.save(source)

    result = clean_logistics(
        source, destination, date(2026, 10, 7),
        yellow_technicians=('Técnico Novo',),
        yellow_providers=('Prestador Novo',),
    )
    output = load_workbook(destination).active

    assert result.records == 3
    assert output['A4'].fill.fgColor.rgb == '00FFFF00'
    assert len(result.reminder_events) == 1
    assert result.reminder_events[0]['source'] == 'amarelo'
    assert result.reminder_events[0]['appointment_at'] == '2026-10-07T11:00:00'
    assert result.reminder_events[0]['remind_at'] == '2026-10-07T10:30:00'


def test_filter_is_saved_as_active_and_hides_sptrans(tmp_path):
    source = tmp_path / 'origem.xlsx'
    destination = tmp_path / 'limpa.xlsx'
    _source(source)

    clean_logistics(source, destination, date(2026, 10, 7))
    sheet = load_workbook(destination).active

    assert sheet.auto_filter.ref == 'A1:P4'
    assert len(sheet.auto_filter.filterColumn) == 2
    assert sheet.sheet_properties.filterMode is True
    assert sheet.row_dimensions[3].hidden is True
    assert sheet.row_dimensions[2].hidden is False
    assert sheet.row_dimensions[4].hidden is False


def test_cleanup_adds_only_unplated_records_from_selected_day(tmp_path):
    source = tmp_path / 'origem.xlsx'
    destination = tmp_path / 'limpa.xlsx'
    _source(source)
    records = [
        {'appointment': datetime(2026, 10, 7, 11, 30), 'client': 'Cliente sem placa',
         'technician': 'Equipe técnica', 'details': 'Três veículos'},
        {'appointment': datetime(2026, 10, 8, 11, 30), 'client': 'Outro dia',
         'technician': 'Outra equipe', 'details': ''},
    ]

    result = clean_logistics(source, destination, date(2026, 10, 7),
                             unplated_records=records)
    sheet = load_workbook(destination).active

    assert result.unplated_rows == 1
    assert result.records == 4
    imported = next(row for row in sheet.iter_rows(min_row=2, values_only=True)
                    if row[1] == 'Cliente sem placa')
    assert imported[2] == 'Equipe técnica'
    assert imported[5] == 'Agendada'
    assert imported[7] == 'Agendamento sem placa'
    assert imported[8] == 'Três veículos'
    assert imported[10] == datetime(2026, 10, 7, 11, 30)
