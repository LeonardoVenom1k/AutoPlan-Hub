import hashlib

import pytest

from automacoes.ajuda.service import (
    DocumentationRelease, ensure_local_documentation,
    validate_documentation_release,
)


def release(content=b'documento'):
    return DocumentationRelease(
        filename='Documentacao_AutoPlan_Hub.docx',
        download_url=(
            'https://raw.githubusercontent.com/LeonardoVenom1k/'
            'AutoPlan-Hub/main/docs/Documentacao_AutoPlan_Hub.docx'
        ),
        sha256=hashlib.sha256(content).hexdigest(),
    )


def test_documentation_release_is_restricted_to_github():
    validate_documentation_release(release())
    invalid = DocumentationRelease(
        'Documentacao_AutoPlan_Hub.docx', 'https://example.com/documento.docx', 'a' * 64,
    )
    with pytest.raises(ValueError):
        validate_documentation_release(invalid)


def test_existing_updated_documentation_is_reused(tmp_path):
    current = tmp_path / 'Documentacao_AutoPlan_Hub.docx'
    current.write_bytes(b'documento')
    path, updated = ensure_local_documentation(release(), tmp_path)
    assert path == current
    assert updated is False
