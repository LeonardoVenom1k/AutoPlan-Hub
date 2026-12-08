# -*- coding: utf-8 -*-
"""Tela da limpeza de planilhas diárias."""
from __future__ import annotations

import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

from app_info import (APP_AUTHOR, APP_NAME, APP_VERSION, AppWindow, REVIEW_NOTICE,
                      apply_window_icon, center_window, fade_in_window,
                      play_notification_sound, show_app_notification)
from automacoes.planilha_mae.theme import COLORS, configure_styles
from automacoes.lembretes.service import register_events
from automacoes.lembretes.service import fetch_unplated_rows
from automacoes.ambiente_trabalho.service import load_config, save_config
from .service import (YELLOW_PROVIDERS, YELLOW_TECHNICIANS, CleanupPreferences, clean_logistics,
                      export_preferences, import_preferences, load_preferences,
                      normalized_output_name, save_preferences)


class CleanupWindow(AppWindow):
    def __init__(self, master=None):
        super().__init__(master)
        self.title('AutoPlan Hub - Limpeza de planilhas diárias')
        self.minsize(850, 610)
        self.configure(bg=COLORS['background'])
        apply_window_icon(self)
        configure_styles(self)
        self.source = tk.StringVar()
        preferences = load_preferences()
        self.destination_dir = tk.StringVar()
        self.output_name = tk.StringVar(value=preferences.output_name)
        self.ms_technicians = list(preferences.ms_technicians)
        self.ms_providers = list(preferences.ms_providers)
        self.environment_config = load_config()
        self.include_unplated = tk.BooleanVar(value=self.environment_config.unplated_import_enabled)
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
        ttk.Label(files, text='Técnicos MS em amarelo', style='Card.TLabel').grid(
            row=4, column=0, sticky='w', pady=(12, 0))
        self.technician_summary = ttk.Label(
            files, text=self._technician_summary(), style='Muted.TLabel')
        self.technician_summary.grid(row=4, column=1, sticky='w', padx=10, pady=(12, 0))
        ttk.Button(files, text='Editar técnicos', command=self._edit_technicians).grid(
            row=4, column=2, pady=(12, 0))
        ttk.Checkbutton(files, text='Incluir as ordens sem placa de hoje',
                        variable=self.include_unplated).grid(
                            row=5, column=0, columnspan=3, sticky='w', pady=(12, 0))
        ttk.Label(files, text=('O original permanece intacto. O resultado inicia filtrado para a data '
                               'de hoje e oculta clientes SPTrans, sem excluir nenhum registro.'),
                  style='Muted.TLabel', wraplength=760, justify='left').grid(
            row=6, column=0, columnspan=3, sticky='w', pady=(8, 0))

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

    def _technician_summary(self):
        return (f'{len(self.ms_technicians)} técnico(s) e '
                f'{len(self.ms_providers)} prestador(es) cadastrado(s).')

    def _edit_technicians(self):
        window = tk.Toplevel(self)
        window.title('Técnicos MS destacados em amarelo')
        window.configure(bg=COLORS['background'])
        window.transient(self)
        window.grab_set()
        apply_window_icon(window)
        frame = ttk.Frame(window, padding=20)
        frame.pack(fill='both', expand=True)
        ttk.Label(frame, text='Técnicos e prestadores MS', style='CardTitle.TLabel').pack(anchor='w')
        ttk.Label(
            frame,
            text=('Preencha um nome por linha. A primeira lista compara a coluna Técnico e a '
                  'segunda compara Prestador de Serviço do Técnico. Linhas vazias e repetidas '
                  'serão removidas ao salvar.'),
            style='Muted.TLabel', wraplength=620, justify='left',
        ).pack(anchor='w', pady=(5, 10))
        ttk.Label(frame, text='Técnicos MS — coluna Técnico', style='Card.TLabel').pack(
            anchor='w', pady=(4, 3))
        technician_editor = tk.Text(frame, height=7, width=78, font=('Segoe UI', 10), wrap='none')
        technician_editor.pack(fill='both', expand=True)
        technician_editor.insert('1.0', '\n'.join(self.ms_technicians))
        ttk.Label(frame, text='Prestadores MS — coluna Prestador de Serviço do Técnico',
                  style='Card.TLabel').pack(anchor='w', pady=(10, 3))
        provider_editor = tk.Text(frame, height=7, width=78, font=('Segoe UI', 10), wrap='none')
        provider_editor.pack(fill='both', expand=True)
        provider_editor.insert('1.0', '\n'.join(self.ms_providers))
        actions = ttk.Frame(frame)
        actions.pack(fill='x', pady=(12, 0))

        def restore_defaults():
            technician_editor.delete('1.0', 'end')
            technician_editor.insert('1.0', '\n'.join(YELLOW_TECHNICIANS))
            provider_editor.delete('1.0', 'end')
            provider_editor.insert('1.0', '\n'.join(YELLOW_PROVIDERS))

        def save_list():
            def cleaned(editor):
                unique, known = [], set()
                for line in editor.get('1.0', 'end').splitlines():
                    name = line.strip()
                    key = name.casefold()
                    if name and key not in known:
                        known.add(key)
                        unique.append(name)
                return unique
            technicians = cleaned(technician_editor)
            providers = cleaned(provider_editor)
            if not technicians and not providers:
                messagebox.showerror('Listas vazias', 'Informe pelo menos um técnico ou prestador MS.', parent=window)
                return
            self.ms_technicians = technicians
            self.ms_providers = providers
            self.technician_summary.config(text=self._technician_summary())
            save_preferences(CleanupPreferences(
                normalized_output_name(self.output_name.get()),
                tuple(technicians), tuple(providers)))
            window.destroy()

        def download_file():
            path = filedialog.asksaveasfilename(
                title='Baixar cadastro de técnicos MS', defaultextension='.json',
                initialfile='tecnicos_ms.json', filetypes=[('Arquivo JSON', '*.json')],
                parent=window)
            if not path:
                return
            save_list_values = CleanupPreferences(
                normalized_output_name(self.output_name.get()),
                tuple(line.strip() for line in technician_editor.get('1.0', 'end').splitlines() if line.strip()),
                tuple(line.strip() for line in provider_editor.get('1.0', 'end').splitlines() if line.strip()))
            export_preferences(path, save_list_values)
            show_app_notification(window, 'Cadastro baixado', f'Arquivo salvo em:\n{path}', kind='success')

        def import_file():
            path = filedialog.askopenfilename(
                title='Importar cadastro de técnicos MS', filetypes=[('Arquivo JSON', '*.json')],
                parent=window)
            if not path:
                return
            try:
                preferences = import_preferences(path)
            except Exception as exc:
                messagebox.showerror('Falha na importação', str(exc), parent=window)
                return
            technician_editor.delete('1.0', 'end')
            technician_editor.insert('1.0', '\n'.join(preferences.ms_technicians))
            provider_editor.delete('1.0', 'end')
            provider_editor.insert('1.0', '\n'.join(preferences.ms_providers))
            self.ms_technicians = list(preferences.ms_technicians)
            self.ms_providers = list(preferences.ms_providers)
            self.technician_summary.config(text=self._technician_summary())
            show_app_notification(window, 'Cadastro importado',
                                  'As listas foram guardadas neste computador.', kind='success')

        ttk.Button(actions, text='Restaurar lista padrão', command=restore_defaults).pack(side='left')
        ttk.Button(actions, text='Importar', command=import_file).pack(side='left', padx=(8, 0))
        ttk.Button(actions, text='Baixar', command=download_file).pack(side='left', padx=(8, 0))
        ttk.Button(actions, text='Cancelar', command=window.destroy).pack(side='right')
        ttk.Button(actions, text='Salvar lista', style='Primary.TButton',
                   command=save_list).pack(side='right', padx=(0, 8))
        center_window(window, 720, 650)
        fade_in_window(window)

    def _run(self):
        try:
            name = normalized_output_name(self.output_name.get())
            destination = Path(self.destination_dir.get()) / name
            environment = self.environment_config
            environment.unplated_import_enabled = self.include_unplated.get()
            save_config(environment)
            unplated_records = ()
            if self.include_unplated.get():
                self.status.config(text='Consultando as ordens sem placa de hoje...')
                self.update_idletasks()
                unplated_records = fetch_unplated_rows(environment.unplated_sheet_url)
            result = clean_logistics(
                self.source.get(), destination,
                yellow_technicians=tuple(self.ms_technicians),
                yellow_providers=tuple(self.ms_providers),
                unplated_records=unplated_records,
            )
            register_events(result.reminder_events)
            renamed_notice = ''
            if result.output_path != destination:
                renamed_notice = (
                    'Já existia um arquivo com o nome informado.\n'
                    f'O novo arquivo foi salvo como: {result.output_path.name}\n\n'
                )
            self.output_name.set(name)
            save_preferences(CleanupPreferences(
                name, tuple(self.ms_technicians), tuple(self.ms_providers)))
        except Exception as exc:
            messagebox.showerror('Falha na limpeza', str(exc))
            return
        play_notification_sound()
        if result.output_path != destination:
            self.status.config(
                text=f'Nome já existente — salva como: {result.output_path.name}')
        else:
            self.status.config(text=f'Planilha concluída: {result.output_path.name}')
        show_app_notification(
            self, 'Planilha limpa — revise antes de entregar',
            f'Registros mantidos: {result.records}\n'
            f'Visíveis no filtro inicial: {result.initially_visible}\n'
            f'Linhas amarelas: {result.yellow_rows}\n'
            f'Ordens sem placa adicionadas hoje: {result.unplated_rows}\n'
            f'Canceladas: {result.cancelled_rows}\n'
            f'Concluídas: {result.completed_rows}\n'
            f'Em andamento: {result.in_progress_rows}\n'
            f'Aguardando gestor: {result.manager_rows}\n\n'
            f'{renamed_notice}'
            f'Arquivo salvo em:\n{result.output_path}\n\n{REVIEW_NOTICE}', kind='success')


def run():
    CleanupWindow().mainloop()


if __name__ == '__main__':
    run()
