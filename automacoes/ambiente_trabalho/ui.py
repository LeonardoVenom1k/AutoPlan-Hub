"""Tela de configuração do ambiente de trabalho."""
import tkinter as tk
from tkinter import ttk

from app_info import (APP_NAME, AppWindow, apply_window_icon, center_window,
                      show_app_notification)
from automacoes.ambiente_trabalho.service import (
    SEM_PLACA_SHEET_URL,
    WorkEnvironmentConfig,
    launch_environment,
    load_config,
    normalize_custom_links,
    save_config,
    set_startup_enabled,
)


class WorkEnvironmentWindow(AppWindow):
    def __init__(self, master=None):
        super().__init__(master)
        self.title(f'{APP_NAME} - Ambiente de trabalho')
        self.configure(bg='#EEF3F8')
        self.minsize(700, 590)
        apply_window_icon(self)
        self.config_data = load_config()
        self.vars = {}
        self.custom_link_rows = []
        self._build()
        center_window(self, 800, 700)

    def _build(self):
        style = ttk.Style(self)
        try:
            style.theme_use('clam')
        except tk.TclError:
            pass
        style.configure('Primary.TButton', font=('Segoe UI', 10, 'bold'), padding=(14, 10))
        style.configure('Secondary.TButton', font=('Segoe UI', 10), padding=(12, 9))
        style.configure('White.TCheckbutton', background='white', font=('Segoe UI', 10))
        style.map('White.TCheckbutton', background=[('active', 'white')])

        self.columnconfigure(0, weight=1)
        self.rowconfigure(1, weight=1)

        header = tk.Frame(self, bg='#17365D', padx=28, pady=20)
        header.grid(row=0, column=0, sticky='ew')
        tk.Label(header, text='Abrir ambiente de trabalho', bg='#17365D', fg='white',
                 font=('Segoe UI', 21, 'bold')).pack(anchor='w')
        tk.Label(header, text='Escolha o que será aberto e salve para as próximas vezes.',
                 bg='#17365D', fg='#D9EAF7', font=('Segoe UI', 10)).pack(anchor='w', pady=(3, 0))

        content = tk.Frame(self, bg='#EEF3F8')
        content.grid(row=1, column=0, sticky='nsew')
        content.columnconfigure(0, weight=1)
        content.rowconfigure(0, weight=1)
        canvas = tk.Canvas(content, bg='#EEF3F8', highlightthickness=0)
        scrollbar = ttk.Scrollbar(content, orient='vertical', command=canvas.yview)
        canvas.configure(yscrollcommand=scrollbar.set)
        canvas.grid(row=0, column=0, sticky='nsew')
        scrollbar.grid(row=0, column=1, sticky='ns')
        body = tk.Frame(canvas, bg='#EEF3F8', padx=28, pady=20)
        body_window = canvas.create_window((0, 0), window=body, anchor='nw')
        body.bind('<Configure>', lambda _event: canvas.configure(scrollregion=canvas.bbox('all')))
        canvas.bind('<Configure>', lambda event: canvas.itemconfigure(body_window, width=event.width))
        canvas.bind('<Enter>', lambda _event: canvas.bind_all(
            '<MouseWheel>', lambda event: canvas.yview_scroll(int(-event.delta / 120), 'units')))
        canvas.bind('<Leave>', lambda _event: canvas.unbind_all('<MouseWheel>'))

        card = tk.Frame(body, bg='white', highlightbackground='#C9D5E3',
                        highlightthickness=1, padx=22, pady=18)
        card.pack(fill='x')
        tk.Label(card, text='Aplicativos de comunicação', bg='white', fg='#17365D',
                 font=('Segoe UI', 13, 'bold')).grid(row=0, column=0, columnspan=3, sticky='w', pady=(0, 10))
        tk.Label(card, text='Abrir', bg='white', fg='#64748B', font=('Segoe UI', 9, 'bold')).grid(row=1, column=0)
        tk.Label(card, text='Ferramenta', bg='white', fg='#64748B', font=('Segoe UI', 9, 'bold')).grid(row=1, column=1, sticky='w')
        tk.Label(card, text='Onde abrir', bg='white', fg='#64748B', font=('Segoe UI', 9, 'bold')).grid(row=1, column=2, sticky='w')
        for row, (key, label) in enumerate((('outlook', 'Outlook'), ('teams', 'Teams'), ('whatsapp', 'WhatsApp')), start=2):
            enabled = tk.BooleanVar(value=getattr(self.config_data, f'{key}_enabled'))
            mode = tk.StringVar(value='Desktop' if getattr(self.config_data, f'{key}_mode') == 'desktop' else 'Web no Chrome')
            self.vars[f'{key}_enabled'] = enabled
            self.vars[f'{key}_mode'] = mode
            ttk.Checkbutton(card, variable=enabled, style='White.TCheckbutton').grid(
                row=row, column=0, padx=(2, 12), pady=6)
            tk.Label(card, text=label, bg='white', fg='#1F2937', font=('Segoe UI', 10)).grid(row=row, column=1, sticky='w', pady=6)
            ttk.Combobox(card, textvariable=mode, state='readonly', width=19,
                         values=('Web no Chrome', 'Desktop')).grid(row=row, column=2, sticky='w', padx=(25, 0), pady=6)
        card.columnconfigure(1, weight=1)

        extras = tk.Frame(body, bg='white', highlightbackground='#C9D5E3',
                          highlightthickness=1, padx=22, pady=18)
        extras.pack(fill='x', pady=(14, 0))
        tk.Label(extras, text='Outras ferramentas', bg='white', fg='#17365D',
                 font=('Segoe UI', 13, 'bold')).pack(anchor='w', pady=(0, 8))
        labels = (
            ('maxtrack', 'Maxtrack GO'), ('zendesk', 'Zendesk'),
            ('chatgpt', 'ChatGPT'), ('downloads', 'Pasta Downloads'),
            ('notepad', 'Bloco de Notas'),
        )
        grid = tk.Frame(extras, bg='white')
        grid.pack(fill='x')
        for index, (key, label) in enumerate(labels):
            var = tk.BooleanVar(value=getattr(self.config_data, f'{key}_enabled'))
            self.vars[f'{key}_enabled'] = var
            ttk.Checkbutton(grid, text=label, variable=var, style='White.TCheckbutton').grid(
                row=index // 2, column=index % 2, sticky='w', padx=(0, 55), pady=7)

        links = tk.Frame(body, bg='white', highlightbackground='#C9D5E3',
                         highlightthickness=1, padx=22, pady=18)
        links.pack(fill='x', pady=(14, 0))
        links_header = tk.Frame(links, bg='white')
        links_header.pack(fill='x')
        tk.Label(links_header, text='Links personalizados', bg='white', fg='#17365D',
                 font=('Segoe UI', 13, 'bold')).pack(side='left')
        ttk.Button(links_header, text='+ Adicionar link',
                   command=self._add_custom_link_row).pack(side='right')
        tk.Label(
            links,
            text='Os links ativos serão abertos depois do ChatGPT, na ordem abaixo.',
            bg='white', fg='#64748B', font=('Segoe UI', 9),
        ).pack(anchor='w', pady=(4, 10))
        self.custom_links_container = tk.Frame(links, bg='white')
        self.custom_links_container.pack(fill='x')
        for item in self.config_data.custom_links:
            self._add_custom_link_row(item)
        if not self.custom_link_rows:
            self._add_custom_link_row()

        reminders = tk.Frame(body, bg='white', highlightbackground='#C9D5E3',
                             highlightthickness=1, padx=22, pady=18)
        reminders.pack(fill='x', pady=(14, 0))
        tk.Label(reminders, text='Lembretes e ordens sem placa', bg='white', fg='#17365D',
                 font=('Segoe UI', 13, 'bold')).pack(anchor='w')
        tk.Label(
            reminders,
            text=('Os amarelos geram um card 30 minutos antes. As ordens sem placa do dia são '
                  'incluídas na planilha durante a limpeza. Nenhuma mensagem é enviada.'),
            bg='white', fg='#64748B', font=('Segoe UI', 9),
            wraplength=700, justify='left',
        ).pack(anchor='w', pady=(4, 10))
        reminders_enabled = tk.BooleanVar(value=self.config_data.reminders_enabled)
        yellow_reminders = tk.BooleanVar(value=self.config_data.yellow_reminders_enabled)
        unplated_import = tk.BooleanVar(value=self.config_data.unplated_import_enabled)
        self.vars['reminders_enabled'] = reminders_enabled
        self.vars['yellow_reminders_enabled'] = yellow_reminders
        self.vars['unplated_import_enabled'] = unplated_import
        ttk.Checkbutton(reminders, text='Ativar lembretes operacionais',
                        variable=reminders_enabled, style='White.TCheckbutton').pack(anchor='w')
        ttk.Checkbutton(reminders, text='Atendimentos amarelos da planilha diária',
                        variable=yellow_reminders, style='White.TCheckbutton').pack(
                            anchor='w', padx=(24, 0), pady=(7, 0))
        ttk.Checkbutton(reminders, text='Incluir ordens sem placa do dia na planilha limpa',
                        variable=unplated_import, style='White.TCheckbutton').pack(
                            anchor='w', padx=(24, 0), pady=(7, 0))
        self.vars['unplated_sheet_url'] = tk.StringVar(
            value=self.config_data.unplated_sheet_url or SEM_PLACA_SHEET_URL)
        ttk.Entry(reminders, textvariable=self.vars['unplated_sheet_url']).pack(
            fill='x', padx=(24, 0), pady=(7, 0))

        browser = tk.Frame(body, bg='white', highlightbackground='#C9D5E3',
                           highlightthickness=1, padx=22, pady=15)
        browser.pack(fill='x', pady=(14, 0))
        chrome_restores = tk.BooleanVar(value=self.config_data.chrome_restores_tabs)
        self.vars['chrome_restores_tabs'] = chrome_restores
        ttk.Checkbutton(
            browser,
            text='O Chrome já restaura minhas abas da sessão anterior',
            variable=chrome_restores,
            style='White.TCheckbutton',
        ).pack(anchor='w')
        tk.Label(
            browser,
            text='Quando marcada, esta opção abre o Chrome sem repetir os links selecionados.',
            bg='white', fg='#64748B', font=('Segoe UI', 9),
        ).pack(anchor='w', padx=(24, 0), pady=(4, 0))
        start_with_windows = tk.BooleanVar(value=self.config_data.start_with_windows)
        self.vars['start_with_windows'] = start_with_windows
        ttk.Checkbutton(
            browser,
            text='Iniciar o AutoPlan Hub com o Windows',
            variable=start_with_windows,
            style='White.TCheckbutton',
        ).pack(anchor='w', pady=(12, 0))
        tk.Label(
            browser,
            text='Ao entrar no computador, mantém o AutoPlan Hub disponível na bandeja.',
            bg='white', fg='#64748B', font=('Segoe UI', 9),
        ).pack(anchor='w', padx=(24, 0), pady=(4, 0))
        open_on_startup = tk.BooleanVar(value=self.config_data.open_environment_on_startup)
        self.vars['open_environment_on_startup'] = open_on_startup
        self.open_on_startup_check = ttk.Checkbutton(
            browser,
            text='Abrir automaticamente o ambiente de trabalho ao iniciar',
            variable=open_on_startup,
            style='White.TCheckbutton',
        )
        self.open_on_startup_check.pack(anchor='w', padx=(24, 0), pady=(12, 0))
        self.open_on_startup_note = tk.Label(
            browser,
            text='Abre os aplicativos, sites e pastas marcados acima junto com o Windows.',
            bg='white', fg='#64748B', font=('Segoe UI', 9),
        )
        self.open_on_startup_note.pack(anchor='w', padx=(48, 0), pady=(4, 0))
        start_with_windows.trace_add('write', self._sync_startup_options)
        self._sync_startup_options()

        note = tk.Label(body,
                        text='As escolhas ficam salvas somente neste computador. O AutoPlan Hub não fecha o Chrome nem altera abas já abertas.',
                        bg='#EEF3F8', fg='#526273', font=('Segoe UI', 9), wraplength=680, justify='left')
        note.pack(anchor='w', pady=(14, 0))

        actions = tk.Frame(self, bg='#E3EAF2', padx=22, pady=12)
        actions.grid(row=2, column=0, sticky='ew')
        ttk.Button(actions, text='Voltar ao menu', style='Secondary.TButton', command=self.destroy).pack(side='left')
        ttk.Button(actions, text='Salvar preferências', style='Secondary.TButton', command=self._save).pack(side='right')
        ttk.Button(actions, text='Salvar e abrir agora', style='Primary.TButton', command=self._save_and_launch).pack(side='right', padx=(0, 10))

    def _sync_startup_options(self, *_args):
        enabled = self.vars['start_with_windows'].get()
        if enabled:
            self.open_on_startup_check.state(['!disabled'])
            self.open_on_startup_note.configure(fg='#64748B')
        else:
            self.vars['open_environment_on_startup'].set(False)
            self.open_on_startup_check.state(['disabled'])
            self.open_on_startup_note.configure(fg='#A0A8B2')

    def _add_custom_link_row(self, item=None):
        item = item or {}
        row = tk.Frame(self.custom_links_container, bg='white')
        row.pack(fill='x', pady=3)
        enabled = tk.BooleanVar(value=bool(item.get('enabled', True)))
        label = tk.StringVar(value=str(item.get('label') or ''))
        url = tk.StringVar(value=str(item.get('url') or ''))
        ttk.Checkbutton(row, variable=enabled, style='White.TCheckbutton').pack(side='left')
        ttk.Entry(row, textvariable=label, width=20).pack(side='left', padx=(8, 6))
        ttk.Entry(row, textvariable=url).pack(side='left', fill='x', expand=True)
        record = {'frame': row, 'enabled': enabled, 'label': label, 'url': url}
        self.custom_link_rows.append(record)
        ttk.Button(row, text='Remover', command=lambda: self._remove_custom_link_row(record)).pack(
            side='left', padx=(6, 0))

    def _remove_custom_link_row(self, record):
        if record in self.custom_link_rows:
            self.custom_link_rows.remove(record)
        record['frame'].destroy()

    def _custom_links_from_form(self):
        return normalize_custom_links([
            {
                'enabled': row['enabled'].get(),
                'label': row['label'].get(),
                'url': row['url'].get(),
            }
            for row in self.custom_link_rows
        ])

    def _config_from_form(self):
        return WorkEnvironmentConfig(
            whatsapp_enabled=self.vars['whatsapp_enabled'].get(),
            whatsapp_mode='desktop' if self.vars['whatsapp_mode'].get() == 'Desktop' else 'web',
            outlook_enabled=self.vars['outlook_enabled'].get(),
            outlook_mode='desktop' if self.vars['outlook_mode'].get() == 'Desktop' else 'web',
            teams_enabled=self.vars['teams_enabled'].get(),
            teams_mode='desktop' if self.vars['teams_mode'].get() == 'Desktop' else 'web',
            maxtrack_enabled=self.vars['maxtrack_enabled'].get(),
            zendesk_enabled=self.vars['zendesk_enabled'].get(),
            chatgpt_enabled=self.vars['chatgpt_enabled'].get(),
            downloads_enabled=self.vars['downloads_enabled'].get(),
            notepad_enabled=self.vars['notepad_enabled'].get(),
            chrome_restores_tabs=self.vars['chrome_restores_tabs'].get(),
            start_with_windows=self.vars['start_with_windows'].get(),
            open_environment_on_startup=self.vars['open_environment_on_startup'].get(),
            custom_links=self._custom_links_from_form(),
            reminders_enabled=self.vars['reminders_enabled'].get(),
            yellow_reminders_enabled=self.vars['yellow_reminders_enabled'].get(),
            unplated_import_enabled=self.vars['unplated_import_enabled'].get(),
            unplated_sheet_url=self.vars['unplated_sheet_url'].get().strip() or SEM_PLACA_SHEET_URL,
        )

    def _save(self, show_message=True):
        try:
            self.config_data = self._config_from_form()
            save_config(self.config_data)
            set_startup_enabled(self.config_data.start_with_windows)
            if show_message:
                show_app_notification(
                    self, 'Preferências salvas',
                    'Suas escolhas foram salvas neste computador.', kind='success')
            return True
        except (OSError, ValueError) as exc:
            show_app_notification(
                self, 'Não foi possível salvar',
                f'Falha ao salvar as preferências:\n{exc}', kind='warning')
            return False

    def _save_and_launch(self):
        if not self._save(show_message=False):
            return
        successes, failures = launch_environment(self.config_data)
        if failures:
            show_app_notification(
                self, 'Ambiente aberto com avisos',
                'Itens abertos:\n- ' + ('\n- '.join(successes) if successes else 'Nenhum') +
                '\n\nNão foi possível abrir:\n- ' + '\n- '.join(failures), kind='warning')
        else:
            show_app_notification(
                self, 'Ambiente de trabalho',
                'As ferramentas selecionadas foram abertas.', kind='success')


if __name__ == '__main__':
    WorkEnvironmentWindow().mainloop()

