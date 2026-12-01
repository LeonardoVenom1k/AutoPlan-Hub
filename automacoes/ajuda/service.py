"""Atualização segura da documentação local do AutoPlan Hub."""
from __future__ import annotations

import base64
import hashlib
import json
import os
import re
import time
import urllib.request
from dataclasses import dataclass
from pathlib import Path
from urllib.parse import urlparse

from app_info import APP_VERSION
from atualizacao.service import ALLOWED_DOWNLOAD_HOSTS, MANIFEST_API_URL


@dataclass(frozen=True)
class DocumentationRelease:
    filename: str
    download_url: str
    sha256: str


def documentation_directory() -> Path:
    base = Path(os.environ.get('LOCALAPPDATA') or os.environ.get('APPDATA') or Path.home())
    return base / 'AutoPlan Hub' / 'Documentacao'


def fetch_documentation_release(timeout: int = 12) -> DocumentationRelease:
    request = urllib.request.Request(
        f'{MANIFEST_API_URL}&documentation={time.time_ns()}',
        headers={
            'User-Agent': f'AutoPlan-Hub/{APP_VERSION}',
            'Accept': 'application/vnd.github+json',
            'Cache-Control': 'no-cache',
        },
    )
    with urllib.request.urlopen(request, timeout=timeout) as response:
        api_payload = json.loads(response.read().decode('utf-8-sig'))
    content = base64.b64decode(str(api_payload['content']).replace('\n', ''))
    payload = json.loads(content.decode('utf-8-sig'))
    release = DocumentationRelease(
        filename=str(payload['documentation_filename']),
        download_url=str(payload['documentation_url']),
        sha256=str(payload['documentation_sha256']).lower(),
    )
    validate_documentation_release(release)
    return release


def validate_documentation_release(release: DocumentationRelease) -> None:
    if release.filename != 'Documentacao_AutoPlan_Hub.docx':
        raise ValueError('Nome da documentação publicada é inválido.')
    parsed = urlparse(release.download_url)
    if parsed.scheme != 'https' or parsed.hostname not in ALLOWED_DOWNLOAD_HOSTS:
        raise ValueError('Endereço da documentação não autorizado.')
    if not re.fullmatch(r'[0-9a-f]{64}', release.sha256):
        raise ValueError('Assinatura da documentação inválida.')


def file_sha256(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open('rb') as source:
        for block in iter(lambda: source.read(1024 * 1024), b''):
            digest.update(block)
    return digest.hexdigest().lower()


def ensure_local_documentation(release: DocumentationRelease,
                               directory: Path | None = None) -> tuple[Path, bool]:
    target_dir = directory or documentation_directory()
    target_dir.mkdir(parents=True, exist_ok=True)
    target = target_dir / release.filename
    if target.is_file() and file_sha256(target) == release.sha256:
        return target, False

    temporary = target.with_suffix('.download')
    request = urllib.request.Request(
        release.download_url,
        headers={'User-Agent': f'AutoPlan-Hub/{APP_VERSION}'},
    )
    digest = hashlib.sha256()
    try:
        with urllib.request.urlopen(request, timeout=60) as response, temporary.open('wb') as output:
            while True:
                block = response.read(1024 * 1024)
                if not block:
                    break
                output.write(block)
                digest.update(block)
        if digest.hexdigest().lower() != release.sha256:
            raise ValueError('A documentação baixada não passou na verificação de integridade.')
        temporary.replace(target)
        return target, True
    except Exception:
        temporary.unlink(missing_ok=True)
        raise
