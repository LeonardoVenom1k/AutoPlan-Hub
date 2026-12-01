# -*- coding: utf-8 -*-
"""Tela de ajuda, documentação e futuros vídeos do AutoPlan Hub."""
import os
import tkinter as tk
import webbrowser
from pathlib import Path
from tkinter import messagebox, ttk

from app_info import APP_AUTHOR, APP_NAME, APP_VERSION, apply_window_icon, center_window


ROOT = Path(__file__).resolve().parents[2]
REPOSITORY_URL = 'https://github.com/LeonardoVenom1k/AutoPlan-Hub'
DOCUMENTATION_URL = REPOSITORY_URL + '/blob/main/docs/Documentacao_AutoPlan_Hub.docx'


class HelpWindow(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(f'{APP_NAME} - Ajuda')
        self.minsize(720, 560)
        self.configure(bg='#EEF3F8')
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
            [('Abrir no GitHub', lambda: webbrowser.open(DOCUMENTATION_URL)),
             ('Abrir documento local', self._open_local_document)],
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
        path = ROOT / 'docs' / 'Documentacao_AutoPlan_Hub.docx'
        if not path.is_file():
            messagebox.showinfo(
                'Documento local indisponível',
                'O documento não está junto desta instalação. Use a opção Abrir no GitHub.',
            )
            return
        try:
            os.startfile(path)
        except OSError as exc:
            messagebox.showerror('Não foi possível abrir', str(exc))


def run():
    HelpWindow().mainloop()


if __name__ == '__main__':
    run()
