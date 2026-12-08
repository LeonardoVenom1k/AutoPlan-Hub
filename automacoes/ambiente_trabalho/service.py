"""Preferências persistentes e abertura segura do ambiente de trabalho."""
from __future__ import annotations

import json
import os
import shutil
import subprocess
import sys
import webbrowser
from dataclasses import asdict, dataclass, field
from pathlib import Path
from typing import Callable


WEB_URLS = {
    'whatsapp': 'https://web.whatsapp.com/',
    'outlook': 'https://outlook.cloud.microsoft/mail/',
    'teams': 'https://teams.cloud.microsoft/',
    'maxtrack': 'https://go.maxtrack.com.br/#List?name=suporte/visitaTecnica',
    'zendesk': 'https://maxtrackhelp.zendesk.com/agent/home/tickets',
    'chatgpt': 'https://chatgpt.com/',
}

SEM_PLACA_SHEET_URL = (
    'https://docs.google.com/spreadsheets/d/'
    '1IjSeOVH8fD6vK51Tf2wDrFatHpPgeDZN3mDlz2hugoY/'
    'edit?gid=395796986#gid=395796986'
)

DESKTOP_URIS = {
    'whatsapp': 'whatsapp:',
    'outlook': 'ms-outlook:',
    'teams': 'msteams:',
}


@dataclass
class WorkEnvironmentConfig:
    whatsapp_enabled: bool = True
    whatsapp_mode: str = 'web'
    outlook_enabled: bool = True
    outlook_mode: str = 'web'
    teams_enabled: bool = True
    teams_mode: str = 'web'
    maxtrack_enabled: bool = True
    zendesk_enabled: bool = True
    chatgpt_enabled: bool = True
    downloads_enabled: bool = True
    notepad_enabled: bool = True
    chrome_restores_tabs: bool = False
    start_with_windows: bool = False
    open_environment_on_startup: bool = False
    custom_links: list[dict[str, object]] = field(default_factory=list)
    reminders_enabled: bool = True
    yellow_reminders_enabled: bool = True
    unplated_import_enabled: bool = True
    unplated_sheet_url: str = SEM_PLACA_SHEET_URL


def config_path() -> Path:
    base = Path(os.environ.get('APPDATA') or Path.home())
    return base / 'AutoPlan Hub' / 'ambiente_trabalho.json'


def load_config(path: Path | None = None) -> WorkEnvironmentConfig:
    target = path or config_path()
    if not target.is_file():
        return WorkEnvironmentConfig()
    try:
        raw = json.loads(target.read_text(encoding='utf-8'))
        allowed = WorkEnvironmentConfig.__dataclass_fields__
        values = {key: value for key, value in raw.items() if key in allowed}
        if 'unplated_import_enabled' not in raw:
            values['unplated_import_enabled'] = bool(raw.get('unplated_reminders_enabled', True))
        if 'open_environment_on_startup' not in raw:
            values['open_environment_on_startup'] = bool(raw.get('start_with_windows', False))
        config = WorkEnvironmentConfig(**values)
        for name in ('whatsapp_mode', 'outlook_mode', 'teams_mode'):
            if getattr(config, name) not in {'web', 'desktop'}:
                setattr(config, name, 'web')
        config.custom_links = normalize_custom_links(config.custom_links)
        return config
    except (OSError, ValueError, TypeError):
        return WorkEnvironmentConfig()


def save_config(config: WorkEnvironmentConfig, path: Path | None = None) -> Path:
    target = path or config_path()
    target.parent.mkdir(parents=True, exist_ok=True)
    temporary = target.with_suffix('.tmp')
    temporary.write_text(
        json.dumps(asdict(config), ensure_ascii=False, indent=2),
        encoding='utf-8',
    )
    temporary.replace(target)
    return target


def startup_command() -> str:
    if getattr(sys, 'frozen', False):
        return f'"{startup_executable_path()}" --auto-ambiente'
    python = Path(sys.executable)
    pythonw = python.with_name('pythonw.exe')
    launcher = pythonw if pythonw.is_file() else python
    main = Path(__file__).resolve().parents[2] / 'main.py'
    return f'"{launcher}" "{main}" --auto-ambiente'


def startup_executable_path() -> Path:
    base = Path(os.environ.get('LOCALAPPDATA') or Path.home())
    return base / 'Programs' / 'AutoPlan Hub' / 'AutoPlan-Hub.exe'


def refresh_startup_installation() -> Path | None:
    """Mantém uma cópia estável do executável para a inicialização do Windows."""
    if not getattr(sys, 'frozen', False):
        return None
    source = Path(sys.executable).resolve()
    target = startup_executable_path()
    target.parent.mkdir(parents=True, exist_ok=True)
    if source != target.resolve() and (
        not target.is_file() or source.stat().st_mtime_ns != target.stat().st_mtime_ns
        or source.stat().st_size != target.stat().st_size
    ):
        temporary = target.with_suffix('.new.exe')
        shutil.copy2(source, temporary)
        temporary.replace(target)
    return target


def set_startup_enabled(enabled: bool) -> None:
    if os.name != 'nt':
        if enabled:
            raise OSError('O início automático está disponível somente no Windows.')
        return
    import winreg
    key_path = r'Software\Microsoft\Windows\CurrentVersion\Run'
    with winreg.OpenKey(winreg.HKEY_CURRENT_USER, key_path, 0, winreg.KEY_SET_VALUE) as key:
        if enabled:
            refresh_startup_installation()
            winreg.SetValueEx(key, 'AutoPlan Hub Ambiente', 0, winreg.REG_SZ, startup_command())
        else:
            try:
                winreg.DeleteValue(key, 'AutoPlan Hub Ambiente')
            except FileNotFoundError:
                pass


def find_chrome() -> Path | None:
    found = shutil.which('chrome') or shutil.which('chrome.exe')
    if found:
        return Path(found)
    roots = [
        os.environ.get('PROGRAMFILES'),
        os.environ.get('PROGRAMFILES(X86)'),
        os.environ.get('LOCALAPPDATA'),
    ]
    candidates = []
    for root in roots:
        if root:
            candidates.append(Path(root) / 'Google' / 'Chrome' / 'Application' / 'chrome.exe')
    return next((item for item in candidates if item.is_file()), None)


def selected_web_urls(config: WorkEnvironmentConfig) -> list[str]:
    urls = []
    for app in ('outlook', 'teams', 'whatsapp'):
        if getattr(config, f'{app}_enabled') and getattr(config, f'{app}_mode') == 'web':
            urls.append(WEB_URLS[app])
    for app in ('maxtrack', 'zendesk', 'chatgpt'):
        if getattr(config, f'{app}_enabled'):
            urls.append(WEB_URLS[app])
    urls.extend(
        item['url'] for item in normalize_custom_links(config.custom_links)
        if item['enabled']
    )
    return urls


def normalize_custom_links(value: object) -> list[dict[str, object]]:
    """Valida links extras e mantém somente endereços HTTP(S)."""
    if not isinstance(value, list):
        return []
    normalized = []
    for item in value:
        if not isinstance(item, dict):
            continue
        label = str(item.get('label') or '').strip()
        url = str(item.get('url') or '').strip()
        if not url:
            continue
        if not url.casefold().startswith(('https://', 'http://')):
            raise ValueError(f'O link "{label or url}" deve começar com http:// ou https://.')
        normalized.append({
            'label': label or url,
            'url': url,
            'enabled': bool(item.get('enabled', True)),
        })
    return normalized


def _open_uri(uri: str) -> None:
    if os.name != 'nt':
        raise OSError('Aplicativos Desktop estão disponíveis somente no Windows.')
    os.startfile(uri)  # type: ignore[attr-defined]


def launch_environment(
    config: WorkEnvironmentConfig,
    uri_opener: Callable[[str], None] = _open_uri,
) -> tuple[list[str], list[str]]:
    """Abre os itens selecionados e devolve (sucessos, falhas)."""
    successes, failures = [], []

    for app, label in (('whatsapp', 'WhatsApp'), ('outlook', 'Outlook'), ('teams', 'Teams')):
        if getattr(config, f'{app}_enabled') and getattr(config, f'{app}_mode') == 'desktop':
            try:
                uri_opener(DESKTOP_URIS[app])
                successes.append(f'{label} Desktop')
            except Exception as exc:
                failures.append(f'{label} Desktop: {exc}')

    urls = selected_web_urls(config)
    if urls:
        try:
            chrome = find_chrome()
            if chrome:
                command = [str(chrome)] if config.chrome_restores_tabs else [str(chrome), *urls]
                subprocess.Popen(command)
                if config.chrome_restores_tabs:
                    successes.append('Chrome com as abas da sessão anterior')
                else:
                    successes.append(f'{len(urls)} ferramenta(s) no navegador')
            else:
                for url in urls:
                    webbrowser.open_new_tab(url)
                successes.append(f'{len(urls)} ferramenta(s) no navegador padrão')
        except Exception as exc:
            failures.append(f'Navegador: {exc}')

    if config.downloads_enabled:
        try:
            downloads = Path.home() / 'Downloads'
            if not downloads.is_dir():
                raise FileNotFoundError(f'Pasta não encontrada: {downloads}')
            _open_uri(str(downloads))
            successes.append('Pasta Downloads')
        except Exception as exc:
            failures.append(f'Pasta Downloads: {exc}')

    if config.notepad_enabled:
        try:
            subprocess.Popen(['notepad.exe'])
            successes.append('Bloco de Notas')
        except Exception as exc:
            failures.append(f'Bloco de Notas: {exc}')

    return successes, failures

