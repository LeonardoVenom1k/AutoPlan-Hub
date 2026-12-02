# -*- coding: utf-8 -*-
"""Tela de ajuda, documentação e futuros vídeos do AutoPlan Hub."""
import os
import threading
import tkinter as tk
import webbrowser
from tkinter import messagebox, ttk

from app_info import APP_AUTHOR, APP_NAME, APP_VERSION, AppWindow, apply_window_icon, center_window
from .service import (documentation_directory, ensure_local_documentation,
                      fetch_documentation_release)


REPOSITORY_URL = 'https://github.com/LeonardoVenom1k/AutoPlan-Hub'


class HelpWindow(AppWindow):
    def __init__(self, master=None):
        super().__init__(master)
        self.title(f'{APP_NAME} - Ajuda')
        self.minsize(720, 560)
        self.configure(bg='#EEF3F8')
        self.documentation_running = False
        apply_window_icon(self)

        header = tk.Frame(self, bg='#17365D', padx=28, pady=20)
        header.pack(fill='x')
        tk.Label(header, text='Ajuda e documentação', bg='#17365D', fg='white',
                 font=('Segoe UI', 20, 'bold')).pack(anchor='w')
        tk.Label(header, text='Informações para usar e conferir as automações do AutoPlan Hub.',
                 bg='#17365D', fg='#D9EAF7', font=('Segoe UI', 10)).pack(anchor='w', pady=(3, 0))

        content = tk.Frame(self, bg='#EEF3F8', padx=26, pady=20)
        content.pack(fill='both', expand=True)
        self._card(
            content, 'Documentação do projeto',
            'Consulte as regras de uso, entradas obrigatórias, validações, segurança e histórico de versões.',
            [('Abrir documentação', self._open_local_document)],
        ).pack(fill='x')
        self._card(
            content, 'Código e versões',
            'O repositório oficial reúne o código-fonte, o README, a documentação e as versões publicadas.',
            [('Abrir repositório', lambda: webbrowser.open(REPOSITORY_URL))],
        ).pack(fill='x', pady=(12, 0))
        self._card(
            content, 'Vídeos tutoriais',
            'Área reservada para vídeos que explicarão cada automação, suas entradas e a revisão do resultado.',
            [('Vídeos em breve', None)], disabled=True,
        ).pack(fill='x', pady=(12, 0))

        footer = tk.Frame(self, bg='#E3EAF2', padx=20, pady=9)
        footer.pack(fill='x', side='bottom')
        tk.Label(footer, text=f'{APP_NAME}  •  {APP_AUTHOR}  •  v{APP_VERSION}',
                 bg='#E3EAF2', fg='#526273', font=('Segoe UI', 9)).pack(side='left')
        ttk.Button(footer, text='Voltar ao menu', command=self.destroy).pack(side='right')
        center_window(self, 780, 650)

    @staticmethod
    def _card(parent, title, description, actions, disabled=False):
        card = tk.Frame(parent, bg='white', highlightbackground='#C9D5E3',
                        highlightthickness=1, padx=20, pady=16)
        tk.Label(card, text=title, bg='white', fg='#17365D',
                 font=('Segoe UI', 14, 'bold')).pack(anchor='w')
        tk.Label(card, text=description, bg='white', fg='#4B5563',
                 font=('Segoe UI', 10), wraplength=660,
                 justify='left').pack(anchor='w', pady=(5, 11))
        buttons = tk.Frame(card, bg='white')
        buttons.pack(anchor='w')
        for label, command in actions:
            ttk.Button(buttons, text=label, command=command,
                       state='disabled' if disabled else 'normal').pack(side='left', padx=(0, 8))
        return card

    def _open_local_document(self):
        if self.documentation_running:
            return
        self.documentation_running = True
        self.title(f'{APP_NAME} - Verificando documentação...')
        threading.Thread(target=self._documentation_worker, daemon=True).start()

    def _documentation_worker(self):
        try:
            release = fetch_documentation_release()
            path, updated = ensure_local_documentation(release)
            self.after(0, self._documentation_ready, path, updated, None)
        except Exception as exc:
            local = documentation_directory() / 'Documentacao_AutoPlan_Hub.docx'
            self.after(0, self._documentation_ready, local if local.is_file() else None, False, exc)

    def _documentation_ready(self, path, updated, error):
        self.documentation_running = False
        self.title(f'{APP_NAME} - Ajuda')
        if path is None:
            messagebox.showerror(
                'Documentação indisponível',
                f'Não foi possível verificar ou baixar a documentação:\n{error}',
            )
            return
        if error:
            messagebox.showwarning(
                'Verificação indisponível',
                'Não foi possível verificar atualizações agora. A cópia local será aberta.',
            )
        try:
            os.startfile(path)
        except OSError as exc:
            messagebox.showerror('Não foi possível abrir', str(exc))


def run():
    HelpWindow().mainloop()


if __name__ == '__main__':
    run()
