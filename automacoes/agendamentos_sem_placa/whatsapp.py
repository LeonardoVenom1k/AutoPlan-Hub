"""Leitura automática do grupo por uma sessão dedicada do WhatsApp Web."""
from __future__ import annotations

import os
import shutil
import socket
import subprocess
import time
from pathlib import Path
from typing import Callable


WHATSAPP_URL = 'https://web.whatsapp.com/'
DEBUG_PORT = 9223
PROFILE_DIR = Path(os.environ.get('LOCALAPPDATA', Path.home())) / 'AutoPlan Hub' / 'WhatsAppProfile'


def _chrome_path() -> Path:
    candidates = [
        Path(os.environ.get('PROGRAMFILES', '')) / 'Google/Chrome/Application/chrome.exe',
        Path(os.environ.get('PROGRAMFILES(X86)', '')) / 'Google/Chrome/Application/chrome.exe',
        Path(os.environ.get('LOCALAPPDATA', '')) / 'Google/Chrome/Application/chrome.exe',
    ]
    for candidate in candidates:
        if candidate.is_file():
            return candidate
    located = shutil.which('chrome') or shutil.which('chrome.exe')
    if located:
        return Path(located)
    raise FileNotFoundError('Google Chrome não encontrado neste computador.')


def _port_ready() -> bool:
    try:
        with socket.create_connection(('127.0.0.1', DEBUG_PORT), timeout=0.5):
            return True
    except OSError:
        return False


def _launch_session() -> None:
    if _port_ready():
        return
    PROFILE_DIR.mkdir(parents=True, exist_ok=True)
    subprocess.Popen(
        [
            str(_chrome_path()),
            f'--remote-debugging-port={DEBUG_PORT}',
            f'--user-data-dir={PROFILE_DIR}',
            '--no-first-run',
            '--no-default-browser-check',
            WHATSAPP_URL,
        ],
        creationflags=getattr(subprocess, 'CREATE_NO_WINDOW', 0),
    )
    deadline = time.monotonic() + 25
    while time.monotonic() < deadline:
        if _port_ready():
            return
        time.sleep(0.5)
    raise RuntimeError('O Chrome não iniciou a sessão automática do WhatsApp.')


def open_whatsapp() -> None:
    """Abre a sessão persistente usada pela leitura automática."""
    _launch_session()


def open_whatsapp(_mode: str = 'web') -> None:
    """Abre a sessão dedicada usada pela leitura automática."""
    _launch_session()


def _driver():
    try:
        from selenium import webdriver
    except ImportError as exc:
        raise RuntimeError(
            'O componente de leitura do WhatsApp não está instalado. '
            'Execute: python -m pip install -r requirements.txt') from exc
    options = webdriver.ChromeOptions()
    options.debugger_address = f'127.0.0.1:{DEBUG_PORT}'
    return webdriver.Chrome(options=options)


def read_group_messages(
        group_name: str,
        progress: Callable[[str], None] | None = None,
        login_timeout: int = 180,
) -> str:
    """Abre o grupo e devolve o texto das mensagens carregadas na conversa."""
    progress = progress or (lambda _message: None)
    progress('Abrindo a sessão segura do WhatsApp Web...')
    _launch_session()
    driver = _driver()

    try:
        from selenium.webdriver.common.by import By
        from selenium.webdriver.common.keys import Keys
        from selenium.webdriver.support.ui import WebDriverWait
    except ImportError as exc:
        driver.quit()
        raise RuntimeError('Falha ao carregar os componentes do WhatsApp.') from exc

    driver.get(WHATSAPP_URL)
    progress('Aguardando o WhatsApp. No primeiro uso, leia o QR Code no Chrome.')
    try:
        WebDriverWait(driver, login_timeout).until(
            lambda current: current.find_elements(By.ID, 'pane-side'))
    except Exception as exc:
        raise RuntimeError(
            'O WhatsApp não ficou disponível. Confira o QR Code e tente novamente.') from exc

    progress(f'Abrindo o grupo {group_name}...')
    search_boxes = driver.find_elements(By.CSS_SELECTOR, '#side div[contenteditable="true"][role="textbox"]')
    if not search_boxes:
        search_boxes = driver.find_elements(By.CSS_SELECTOR, 'div[contenteditable="true"][role="textbox"]')
    if not search_boxes:
        raise RuntimeError('Não foi possível localizar a pesquisa de conversas.')
    search = search_boxes[0]
    search.click()
    search.send_keys(Keys.CONTROL, 'a')
    search.send_keys(group_name)

    def find_group(current):
        escaped = group_name.replace('"', '\\"')
        matches = current.find_elements(By.CSS_SELECTOR, f'#pane-side span[title="{escaped}"]')
        if matches:
            return matches[0]
        partial = current.find_elements(
            By.XPATH, f'//*[@id="pane-side"]//span[contains(@title, "{group_name}")]')
        return partial[0] if partial else False

    try:
        group = WebDriverWait(driver, 25).until(find_group)
        driver.execute_script('arguments[0].click();', group)
        WebDriverWait(driver, 20).until(lambda current: current.find_elements(By.ID, 'main'))
    except Exception as exc:
        raise RuntimeError(
            f'O grupo “{group_name}” não foi encontrado. Confira o nome nas configurações.') from exc

    progress('Lendo as confirmações do grupo...')
    messages: set[str] = set()
    unchanged = 0
    for _ in range(50):
        batch = driver.execute_script(
            """
            return Array.from(document.querySelectorAll('#main [data-pre-plain-text]'))
              .map(node => (node.innerText || node.textContent || '').trim())
              .filter(Boolean);
            """) or []
        before = len(messages)
        messages.update(str(item).strip() for item in batch if str(item).strip())
        unchanged = unchanged + 1 if len(messages) == before else 0
        if unchanged >= 4:
            break
        moved = driver.execute_script(
            """
            const item = document.querySelector('#main [data-pre-plain-text]');
            if (!item) return false;
            let parent = item.parentElement;
            while (parent && parent !== document.body) {
              const style = getComputedStyle(parent);
              if (parent.scrollHeight > parent.clientHeight &&
                  ['auto', 'scroll'].includes(style.overflowY)) {
                parent.scrollTop = 0;
                return true;
              }
              parent = parent.parentElement;
            }
            return false;
            """)
        if not moved:
            break
        time.sleep(1.1)

    confirmations = [message for message in messages
                     if 'confirmação de agendamento' in message.casefold()
                     or 'confirmacao de agendamento' in message.casefold()]
    if not confirmations:
        raise RuntimeError('Nenhuma confirmação de agendamento foi encontrada nas mensagens carregadas.')
    progress(f'{len(confirmations)} confirmação(ões) encontrada(s).')
    return '\n\nCONFIRMAÇÃO DE AGENDAMENTO\n'.join(confirmations)
