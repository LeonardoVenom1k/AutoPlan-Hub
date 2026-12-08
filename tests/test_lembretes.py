from datetime import datetime, timedelta

from automacoes.lembretes.service import (
    due_events, google_sheet_csv_url, list_events, make_event, mark_notified,
    register_events, remove_event, set_event_status,
)


def test_google_sheet_url_e_convertida_para_csv():
    source = ('https://docs.google.com/spreadsheets/d/abc123/'
              'edit?gid=456#gid=456')
    assert google_sheet_csv_url(source) == (
        'https://docs.google.com/spreadsheets/d/abc123/export?format=csv&gid=456')


def test_lembrete_e_exibido_uma_vez_trinta_minutos_antes(tmp_path):
    path = tmp_path / 'lembretes.json'
    now = datetime(2026, 12, 8, 9, 30)
    event = make_event(
        'amarelo', now + timedelta(minutes=30), 'Cliente MS', 'Técnico A',
        identifier='123',
    )

    assert register_events([event], path, now) == 1
    due = due_events({'amarelo'}, path, now)
    assert [item['id'] for item in due] == [event['id']]

    mark_notified(due, path)
    assert due_events({'amarelo'}, path, now + timedelta(minutes=1)) == []


def test_fonte_desativada_nao_dispara_lembrete(tmp_path):
    path = tmp_path / 'lembretes.json'
    now = datetime(2026, 12, 8, 9, 30)
    event = make_event('sem_placa', now + timedelta(minutes=30), 'Cliente', 'Técnico')
    register_events([event], path, now)

    assert due_events({'amarelo'}, path, now) == []


def test_cobrado_ou_cancelado_nao_dispara_e_situacao_e_preservada(tmp_path):
    path = tmp_path / 'lembretes.json'
    now = datetime(2026, 12, 8, 9, 30)
    event = make_event('amarelo', now + timedelta(minutes=30), 'Cliente', 'Técnico')
    register_events([event], path, now)

    assert set_event_status(event['id'], 'charged', path)
    assert due_events({'amarelo'}, path, now) == []
    register_events([event], path, now)
    assert list_events(now.date(), path)[0]['status'] == 'charged'


def test_removido_nao_volta_ao_registrar_novamente(tmp_path):
    path = tmp_path / 'lembretes.json'
    now = datetime(2026, 12, 8, 9, 30)
    event = make_event('sem_placa', now + timedelta(minutes=30), 'Cliente', 'Técnico')
    register_events([event], path, now)

    assert remove_event(event['id'], path)
    register_events([event], path, now)
    assert list_events(now.date(), path) == []
