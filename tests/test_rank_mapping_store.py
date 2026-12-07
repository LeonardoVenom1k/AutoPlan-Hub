import json

from automacoes.planilha_rank.mapping_store import (
    export_mapping, import_mapping, load_mapping, mapping_path, save_mapping,
)


def test_cadastro_rank_e_guardado_no_localappdata(tmp_path, monkeypatch):
    monkeypatch.setenv('LOCALAPPDATA', str(tmp_path / 'local'))
    mapping = {
        'tecnico::joao': 'Supervisor A',
        'prestador::empresa': 'Supervisor A',
    }
    saved = save_mapping(mapping)
    assert saved == mapping_path()
    assert load_mapping() == mapping


def test_cadastro_rank_pode_ser_baixado_e_importado(tmp_path, monkeypatch):
    monkeypatch.setenv('LOCALAPPDATA', str(tmp_path / 'local'))
    save_mapping({'tecnico::maria': 'Supervisora B'})
    portable = tmp_path / 'vinculos.json'
    export_mapping(portable)
    payload = json.loads(portable.read_text(encoding='utf-8'))
    assert payload['schema_version'] == 1
    mapping_path().unlink()
    _, count = import_mapping(portable)
    assert count == 1
    assert load_mapping()['tecnico::maria'] == 'Supervisora B'
