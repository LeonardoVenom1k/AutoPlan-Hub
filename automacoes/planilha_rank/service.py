"""Orquestra a geração da Planilha Rank sem depender da interface."""
from dataclasses import dataclass
from pathlib import Path

from . import engine
from .mapping_store import load_mapping


@dataclass(frozen=True)
class RankJobConfig:
    mother_file: str
    final_file: str
    output_dir: str
    year: int
    month: int
    previous_rank: str = ''
    overwrite: bool = False


@dataclass(frozen=True)
class RankJobResult:
    output: Path
    base_rank: int
    occurrences: int
    vehicle: int
    unmapped: int
    mapped: int
    mapping_technicians: int
    mapping_providers: int


def planned_output(config):
    return Path(config.output_dir) / engine.output_filename(config.year, config.month)


def validate(config):
    if not Path(config.mother_file).is_file():
        raise ValueError('Selecione uma Planilha Mãe válida.')
    if not Path(config.final_file).is_file():
        raise ValueError('Selecione o relatório final mais recente usado na comparação.')
    if not Path(config.output_dir).is_dir():
        raise ValueError('Selecione uma pasta de saída válida.')
    if not 2000 <= config.year <= 2100 or not 1 <= config.month <= 12:
        raise ValueError('Selecione um mês e ano válidos.')


def process(config, progress=lambda value, message: None):
    validate(config)
    output = planned_output(config)
    if output.exists() and not config.overwrite:
        raise FileExistsError(output)
    report = []
    progress(2, 'Preparando a Planilha Rank...')
    mapping = load_mapping()
    counts = engine.create_rank_workbook(
        config.mother_file, output, '', report, progress,
        final_file=config.final_file, year=config.year, month=config.month,
        supervision_mapping=mapping,
    )
    engine.create_native_pivots(output, report, progress)
    progress(100, 'Planilha Rank concluída.')
    return RankJobResult(output, **counts)

