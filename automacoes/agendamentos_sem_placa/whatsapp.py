"""Abertura do WhatsApp escolhido pelo operador."""
from __future__ import annotations

import os
import webbrowser


WHATSAPP_WEB_URL = 'https://web.whatsapp.com/'


def open_whatsapp(mode: str = 'web') -> None:
    """Abre o WhatsApp Desktop existente ou o WhatsApp Web padrão."""
    if mode == 'desktop':
        try:
            os.startfile('whatsapp:')
        except OSError as exc:
            raise RuntimeError(
                'O WhatsApp Desktop não foi encontrado. Instale o aplicativo ou use o modo Web.') from exc
        return
    webbrowser.open(WHATSAPP_WEB_URL)
