from datetime import date, datetime, time
from zipfile import ZipFile

from openpyxl import Workbook, load_workbook

from automacoes.agendamentos_sem_placa.service import (
    Appointment, ParseResult, create_workbook, parse_confirmations,
    delete_exported_chat, read_exported_chat, update_workbook,
)


MESSAGES = """
CONFIRMAÇÃO DE AGENDAMENTO
Data e horário: a partir de 12/11/26 08:30 2 a 3 placas por dia ATÉ 26/11
Empresa: Veronese Transporte - Paulínia
Equipe técnica: Solutracker

CONFIRMAÇÃO DE AGENDAMENTO
Data e horário: a partir do dia 16/11/2026 09:00
3 - 16/11 - Instalação
3 - 17/11 - Instalação
3 - 18/11 - Instalação
3 - 19/11 - Instalação
3 - 20/11 - Instalação
3 - 23/11 - Instalação
2 - 24/11 - Instalação
Equipe técnica: Autech Rastreadores
Cliente: Ritmo

CONFIRMAÇÃO DE AGENDAMENTO
Data e horário: 16/11/2026 09:00
Data e horário: 17/11/2026 09:00
Data e horário: 18/11/2026 09:00
Data e horário: 19/11/2026 09:00
Data e horário: 20/11/2026 09:00
Data e horário: 23/11/2026 09:00
Data e horário: 24/11/2026 09:00
Equipe técnica: Autech Rastreadores
Cliente: Ritmo

CONFIRMAÇÃO DE AGENDAMENTO
Data e horário:23/11/26 Até 25/11/26 09:00
Empresa: Cita
Equipe técnica: PH INSTALACOES - FVT - SAO PAULO/SP
"""


def test_parser_expands_ranges_and_ignores_old_dates():
    result = parse_confirmations(MESSAGES, date(2026, 11, 18))

    assert len(result.appointments) == 17
    assert result.ignored_old == 8
    assert result.warnings == ()
    assert Appointment(date(2026, 11, 26), time(8, 30),
                       'Veronese Transporte - Paulínia', 'Solutracker') in result.appointments
    assert Appointment(date(2026, 11, 24), time(9, 0),
                       'Ritmo', 'Autech Rastreadores') in result.appointments
    assert Appointment(date(2026, 11, 25), time(9, 0),
                       'Cita', 'PH INSTALACOES - FVT - SAO PAULO/SP') in result.appointments


def test_update_keeps_existing_edits_and_adds_only_new_rows(tmp_path):
    path = tmp_path / 'controle.xlsx'
    workbook = Workbook()
    sheet = workbook.active
    sheet.append(['DATA', 'HORÁRIO', 'CLIENTE', 'TÉCNICO'])
    sheet.append([datetime(2026, 11, 23), time(9, 0), 'Cita', 'Técnico alterado manualmente'])
    sheet['C2'] = 'Cliente editado manualmente'
    workbook.save(path)
    parsed = ParseResult((
        Appointment(date(2026, 11, 23), time(9, 0), 'Cita', 'PH Instalações'),
        Appointment(date(2026, 11, 24), time(9, 0), 'Ritmo', 'Autech'),
    ), 0, ())

    result = update_workbook(path, parsed, yellow=True)
    updated = load_workbook(path)
    sheet = updated.active

    assert result.added == 2
    assert result.backup.is_file()
    assert sheet['C2'].value == 'Cliente editado manualmente'
    assert sheet.max_row == 4
    assert all(sheet.cell(3, column).fill.fgColor.rgb == '00FFFF00' for column in range(1, 5))


def test_exact_existing_record_is_not_added_again(tmp_path):
    path = tmp_path / 'controle.xlsx'
    workbook = Workbook()
    sheet = workbook.active
    sheet.append(['DATA', 'HORÁRIO', 'CLIENTE', 'TÉCNICO'])
    sheet.append([datetime(2026, 11, 24), time(9, 0), 'Ritmo', 'Autech'])
    workbook.save(path)
    parsed = ParseResult((
        Appointment(date(2026, 11, 24), time(9, 0), ' ritmo ', 'AUTECH'),
    ), 0, ())

    result = update_workbook(path, parsed)

    assert result.added == 0
    assert result.duplicates == 1
    assert load_workbook(path).active.max_row == 2


def test_truncated_technician_name_does_not_duplicate_same_appointment(tmp_path):
    path = tmp_path / 'controle.xlsx'
    workbook = Workbook()
    sheet = workbook.active
    sheet.append(['DATA', 'HORÁRIO', 'CLIENTE', 'TÉCNICO'])
    sheet.append([datetime(2026, 11, 24), time(9, 0), 'Cita', 'PH INSTALACOES - FVT'])
    workbook.save(path)
    parsed = ParseResult((
        Appointment(date(2026, 11, 24), time(9, 0), 'Cita',
                    'PH INSTALACOES - FVT - SAO PAULO/SP'),
    ), 0, ())

    result = update_workbook(path, parsed)

    assert result.added == 0
    assert result.duplicates == 1


def test_reads_whatsapp_export_directly_from_zip(tmp_path):
    path = tmp_path / 'Conversa do WhatsApp.zip'
    with ZipFile(path, 'w') as archive:
        archive.writestr('_chat.txt', MESSAGES.encode('utf-8'))
        archive.writestr('imagem.jpg', b'not-an-image')

    text = read_exported_chat(path)

    assert 'CONFIRMAÇÃO DE AGENDAMENTO' in text


def test_deletes_only_selected_txt_or_zip(tmp_path):
    exported = tmp_path / 'conversa.txt'
    exported.write_text('mensagens', encoding='utf-8')

    delete_exported_chat(exported)

    assert not exported.exists()


def test_refuses_to_delete_non_chat_file(tmp_path):
    workbook = tmp_path / 'controle.xlsx'
    workbook.write_bytes(b'keep-me')

    try:
        delete_exported_chat(workbook)
    except ValueError as exc:
        assert 'somente a conversa TXT ou ZIP' in str(exc)
    else:
        raise AssertionError('A exclusão de arquivo não TXT/ZIP deveria ser recusada.')
    assert workbook.exists()


def test_create_workbook_uses_control_layout(tmp_path):
    path = tmp_path / 'novo-controle.xlsx'
    parsed = ParseResult((
        Appointment(date(2026, 11, 24), time(9, 0), 'Ritmo', 'Autech Rastreadores'),
    ), 0, ())

    result = create_workbook(path, parsed, yellow=True)
    sheet = load_workbook(path).active

    assert result.added == 1
    assert result.backup is None
    assert [sheet.cell(1, column).value for column in range(1, 5)] == [
        'DATA', 'HORÁRIO', 'CLIENTE', 'TÉCNICO']
    assert sheet.auto_filter.ref == 'A1:D2'
    assert sheet['A2'].number_format == 'dd/mm/yyyy'
    assert sheet['B2'].number_format == 'hh:mm'
    assert all(sheet.cell(2, column).fill.fgColor.rgb == '00FFFF00' for column in range(1, 5))
