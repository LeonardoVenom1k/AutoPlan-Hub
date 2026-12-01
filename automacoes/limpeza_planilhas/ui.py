# -*- coding: utf-8 -*-
"""Tela da limpeza de planilhas diárias."""
from __future__ import annotations

import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

from app_info import (APP_AUTHOR, APP_NAME, APP_VERSION, REVIEW_NOTICE,
                      apply_window_icon, center_window, play_notification_sound)
from automacoes.planilha_mae.theme import COLORS, configure_styles
from .service import (CleanupPreferences, clean_logistics, load_preferences,
                      normalized_output_name, save_preferences)


class CleanupWindow(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title('AutoPlan Hub - Limpeza de planilhas diárias')
        self.minsize(850, 610)
        self.configure(bg=COLORS['background'])
        apply_window_icon(self)
        configure_styles(self)
        self.source = tk.StringVar()
        preferences = load_preferences()
        self.destination_dir = tk.StringVar()
        self.output_name = tk.StringVar(value=preferences.output_name)
        self.model = tk.StringVar(value='logistica')
        self._build()
        center_window(self, 920, 650)

    def _build(self):
        header = tk.Frame(self, bg=COLORS['navy'], padx=28, pady=20)
        header.pack(fill='x')
        tk.Label(header, text='Limpeza de planilhas diárias', bg=COLORS['navy'], fg='white',
                 font=('Segoe UI', 20, 'bold')).pack(anchor='w')
        tk.Label(header, text='Organize o relatório diário sem alterar o arquivo original.',
                 bg=COLORS['navy'], fg='#D9EAF7', font=('Segoe UI', 10)).pack(anchor='w', pady=(3, 0))

        body = ttk.Frame(self, padding=24)
        body.pack(fill='both', expand=True)
        models = ttk.Frame(body, style='Card.TFrame', padding=18)
        models.pack(fill='x', pady=(0, 14))
        ttk.Label(models, text='1. Tipo de planilha', style='CardTitle.TLabel').grid(
            row=0, column=0, columnspan=3, sticky='w', pady=(0, 12))
        ttk.Radiobutton(models, text='Logística', variable=self.model,
                        value='logistica').grid(row=1, column=0, sticky='w')
        ttk.Radiobutton(models, text='Raízen (em desenvolvimento)', state='disabled').grid(
            row=1, column=1, sticky='w', padx=(28, 0))
        ttk.Radiobutton(models, text='SPTrans (em desenvolvimento)', state='disabled').grid(
            row=1, column=2, sticky='w', padx=(28, 0))

        files = ttk.Frame(body, style='Card.TFrame', padding=18)
        files.pack(fill='x', pady=(0, 14))
        files.columnconfigure(1, weight=1)
        ttk.Label(files, text='2. Arquivos', style='CardTitle.TLabel').grid(
            row=0, column=0, columnspan=3, sticky='w', pady=(0, 12))
        ttk.Label(files, text='Planilha original', style='Card.TLabel').grid(row=1, column=0, sticky='w')
        ttk.Entry(files, textvariable=self.source, state='readonly').grid(
            row=1, column=1, sticky='ew', padx=10)
        ttk.Button(files, text='Selecionar', command=self._pick_source).grid(row=1, column=2)
        ttk.Label(files, text='Pasta para salvar', style='Card.TLabel').grid(
            row=2, column=0, sticky='w', pady=(12, 0))
        ttk.Entry(files, textvariable=self.destination_dir, state='readonly').grid(
            row=2, column=1, sticky='ew', padx=10, pady=(12, 0))
        ttk.Button(files, text='Escolher pasta', command=self._pick_destination).grid(
            row=2, column=2, pady=(12, 0))
        ttk.Label(files, text='Nome da planilha limpa', style='Card.TLabel').grid(
            row=3, column=0, sticky='w', pady=(12, 0))
        ttk.Entry(files, textvariable=self.output_name).grid(
            row=3, column=1, sticky='ew', padx=10, pady=(12, 0))
        ttk.Label(files, text='O nome será lembrado no próximo uso.',
                  style='Muted.TLabel').grid(row=3, column=2, sticky='w', pady=(12, 0))
        ttk.Label(files, text=('O original permanece intacto. O resultado inicia filtrado para a data '
                               'de hoje e oculta clientes SPTrans, sem excluir nenhum registro.'),
                  style='Muted.TLabel', wraplength=760, justify='left').grid(
            row=4, column=0, columnspan=3, sticky='w', pady=(12, 0))

        self.status = ttk.Label(body, text='Selecione a planilha diária de Logística.',
                                style='Muted.TLabel')
        self.status.pack(anchor='w', pady=(2, 0))

        footer = tk.Frame(self, bg='#E2EAF2', padx=24, pady=10)
        footer.pack(fill='x', side='bottom')
        tk.Label(footer, text=f'{APP_NAME}  •  {APP_AUTHOR}  •  v{APP_VERSION}',
                 bg='#E2EAF2', fg=COLORS['muted'], font=('Segoe UI', 9)).pack(side='left')
        ttk.Button(footer, text='Limpar planilha', style='Primary.TButton',
                   command=self._run).pack(side='right')
        ttk.Button(footer, text='Voltar ao menu', command=self.destroy).pack(
            side='right', padx=(0, 10))

    def _pick_source(self):
        path = filedialog.askopenfilename(title='Selecione a planilha diária de Logística',
                                          filetypes=[('Planilhas do Excel', '*.xlsx *.xlsm')])
        if not path:
            return
        self.source.set(path)
        source = Path(path)
        self.destination_dir.set(str(source.parent))
        self.status.config(text='Planilha selecionada. Confira o destino e execute a limpeza.')

    def _pick_destination(self):
        path = filedialog.askdirectory(
            title='Selecione a pasta para salvar a planilha limpa',
            initialdir=self.destination_dir.get() or None,
        )
        if path:
            self.destination_dir.set(path)

    def _run(self):
        try:
            name = normalized_output_name(self.output_name.get())
            destination = Path(self.destination_dir.get()) / name
            result = clean_logistics(self.source.get(), destination)
            self.output_name.set(name)
            save_preferences(CleanupPreferences(name))
        except Exception as exc:
            messagebox.showerror('Falha na limpeza', str(exc))
            return
        play_notification_sound()
        self.status.config(text=f'Planilha concluída: {result.output_path.name}')
        messagebox.showwarning(
            'Planilha limpa — revisão necessária',
            f'Registros mantidos: {result.records}\n'
            f'Visíveis no filtro inicial: {result.initially_visible}\n'
            f'Linhas amarelas: {result.yellow_rows}\n'
            f'Canceladas: {result.cancelled_rows}\n'
            f'Concluídas: {result.completed_rows}\n'
            f'Em andamento: {result.in_progress_rows}\n'
            f'Aguardando gestor: {result.manager_rows}\n\n'
            f'Arquivo salvo em:\n{result.output_path}\n\n{REVIEW_NOTICE}',
        )


def run():
    CleanupWindow().mainloop()


if __name__ == '__main__':
    run()
