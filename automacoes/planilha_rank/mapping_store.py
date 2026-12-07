"""Cadastro local e portátil dos vínculos de supervisão da Planilha Rank."""
from __future__ import annotations

import json
import os
import shutil
from pathlib import Path


def mapping_path() -> Path:
    base = Path(os.environ.get('LOCALAPPDATA') or os.environ.get('APPDATA') or Path.home())
    return base / 'AutoPlan Hub' / 'mapeamento_supervisao.json'


def _validated(payload) -> dict[str, str]:
    raw = payload.get('mapping', payload) if isinstance(payload, dict) else {}
    if not isinstance(raw, dict):
        raise ValueError('O arquivo de vínculos não possui um formato válido.')
    allowed = ('tecnico::', 'tecnico_nome::', 'prestador::')
    result = {}
    for key, value in raw.items():
        key, value = str(key).strip(), str(value).strip()
        if key.startswith(allowed) and value:
            result[key] = value
    if not result:
        raise ValueError('Nenhum vínculo válido entre técnico, prestador e supervisão foi encontrado.')
    return result


def load_mapping(path: Path | None = None) -> dict[str, str]:
    target = path or mapping_path()
    if not target.is_file():
        return {}
    try:
        return _validated(json.loads(target.read_text(encoding='utf-8')))
    except (OSError, ValueError, TypeError, json.JSONDecodeError):
        return {}


def save_mapping(mapping: dict[str, str], path: Path | None = None) -> Path:
    target = path or mapping_path()
    target.parent.mkdir(parents=True, exist_ok=True)
    clean = _validated({'mapping': mapping})
    temporary = target.with_suffix('.tmp')
    temporary.write_text(json.dumps({
        'schema_version': 1,
        'description': 'Vínculos entre técnicos, prestadores e supervisão do AutoPlan Hub.',
        'mapping': clean,
    }, ensure_ascii=False, indent=2), encoding='utf-8')
    temporary.replace(target)
    return target


def import_mapping(source: str | Path) -> tuple[Path, int]:
    source = Path(source)
    if not source.is_file():
        raise FileNotFoundError('Selecione um arquivo de vínculos válido.')
    if source.suffix.casefold() in {'.xlsx', '.xlsm'}:
        from .engine import load_supervision_mapping
        mapping = load_supervision_mapping(source)
    else:
        mapping = _validated(json.loads(source.read_text(encoding='utf-8')))
    target = save_mapping(mapping)
    return target, len(mapping)


def export_mapping(destination: str | Path) -> Path:
    source = mapping_path()
    if not source.is_file():
        raise FileNotFoundError('Ainda não há um cadastro local de vínculos para baixar.')
    destination = Path(destination)
    destination.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(source, destination)
    return destination

