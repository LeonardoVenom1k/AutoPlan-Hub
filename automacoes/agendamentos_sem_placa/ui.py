# -*- coding: utf-8 -*-
"""Interface do controle de agendamentos sem placa."""
from __future__ import annotations

import queue
import threading
import tkinter as tk
from datetime import date, datetime
from tkinter import filedialog, messagebox, ttk

from app_info import (APP_AUTHOR, APP_NAME, APP_VERSION, REVIEW_NOTICE,
                      apply_window_icon, center_window, play_notification_sound)
from automacoes.planilha_mae.theme import COLORS, configure_styles
from .service import (ParseResult, create_workbook, delete_exported_chat, load_config,
                      parse_confirmations, read_exported_chat, save_config, update_workbook)
from .whatsapp import open_whatsapp


class NoPlateWindow(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title('AutoPlan Hub - Agendamentos sem placa')
        self.minsize(930, 680)
        self.configure(bg=COLORS['background'])
        apply_window_icon(self)
        configure_styles(self)

        saved = load_config()
        self.workbook_path = tk.StringVar(value=saved.get('workbook', ''))
        self.mode = tk.StringVar(value=saved.get('mode', 'create'))
        stored_source = saved.get('whatsapp_mode', 'web')
        self.whatsapp_mode = tk.StringVar(
            value='desktop' if stored_source == 'desktop' else 'web')
        self.chat_export_path = tk.StringVar()
        self.cutoff = tk.StringVar(value=date.today().strftime('%d/%m/%Y'))
        self.mark_yellow = tk.BooleanVar(value=False)
        self.events: queue.Queue = queue.Queue()
        self.parsed = ParseResult((), 0, ())
        self.worker = None

        self._build_header()
        self._build_content()
        self._build_footer()
        self._mode_changed()
        center_window(self, 1040, 780)
        self.after(120, self._poll_events)

    def _build_header(self):
        header = tk.Frame(self, bg=COLORS['navy'], padx=28, pady=19)
        header.pack(fill='x')
        tk.Label(header, text='Agendamentos sem placa', bg=COLORS['navy'], fg='white',
                 font=('Segoe UI', 20, 'bold')).pack(anchor='w')
        tk.Label(
            header,
            text='Importe a conversa exportada e acrescente somente os novos atendimentos ao controle.',
            bg=COLORS['navy'], fg='#D9EAF7', font=('Segoe UI', 10),
        ).pack(anchor='w', pady=(3, 0))

    def _card(self, parent, title):
        card = ttk.Frame(parent, style='Card.TFrame', padding=16)
        card.pack(fill='x', pady=(0, 12))
        ttk.Label(card, text=title, style='CardTitle.TLabel').grid(
            row=0, column=0, columnspan=4, sticky='w', pady=(0, 10))
        card.columnconfigure(1, weight=1)
        return card

    def _build_content(self):
        container = tk.Frame(self, bg=COLORS['background'])
        container.pack(fill='both', expand=True)
        canvas = tk.Canvas(container, bg=COLORS['background'], highlightthickness=0)
        scrollbar = ttk.Scrollbar(container, orient='vertical', command=canvas.yview)
        canvas.configure(yscrollcommand=scrollbar.set)
        canvas.pack(side='left', fill='both', expand=True)
        scrollbar.pack(side='right', fill='y')
        shell = ttk.Frame(canvas, padding=(24, 18, 24, 8))
        window = canvas.create_window((0, 0), window=shell, anchor='nw')
        shell.bind('<Configure>', lambda _event: canvas.configure(scrollregion=canvas.bbox('all')))
        canvas.bind('<Configure>', lambda event: canvas.itemconfigure(window, width=event.width))

        source = self._card(shell, '1. Origem das confirmações')
        ttk.Radiobutton(source, text='WhatsApp Desktop', variable=self.whatsapp_mode,
                        value='desktop', command=self._save_preferences).grid(
            row=1, column=0, sticky='w')
        ttk.Radiobutton(source, text='WhatsApp Web', variable=self.whatsapp_mode,
                        value='web', command=self._save_preferences).grid(
            row=1, column=1, sticky='w', padx=(10, 0))
        ttk.Label(source, text='Conversa exportada', style='Card.TLabel').grid(
            row=2, column=0, sticky='w', pady=(10, 0))
        ttk.Entry(source, textvariable=self.chat_export_path, state='readonly').grid(
            row=2, column=1, columnspan=2, sticky='ew', padx=(10, 10), pady=(10, 0))
        self.read_button = ttk.Button(
            source, text='Selecionar TXT ou ZIP', style='Primary.TButton',
            command=self._import_exported)
        self.read_button.grid(row=2, column=3, pady=(10, 0))
        ttk.Button(source, text='Abrir WhatsApp', command=self._open_whatsapp).grid(
            row=1, column=3)
        ttk.Label(
            source,
            text=('Exporte a conversa do grupo e selecione o arquivo TXT ou ZIP. Depois que a '
                  'planilha for concluída, o arquivo exportado será apagado automaticamente.'),
            style='Muted.TLabel', wraplength=760, justify='left',
        ).grid(row=3, column=0, columnspan=4, sticky='w', pady=(8, 8))

        target = self._card(shell, '2. Planilha e período')
        ttk.Radiobutton(target, text='Criar nova planilha', variable=self.mode,
                        value='create', command=self._mode_changed).grid(
            row=1, column=0, sticky='w')
        ttk.Radiobutton(target, text='Atualizar uma planilha existente', variable=self.mode,
                        value='update', command=self._mode_changed).grid(
            row=1, column=1, columnspan=2, sticky='w', padx=(10, 0))
        ttk.Label(target, text='Planilha de controle', style='Card.TLabel').grid(
            row=2, column=0, sticky='w', pady=(12, 0))
        ttk.Entry(target, textvariable=self.workbook_path).grid(
            row=2, column=1, columnspan=2, sticky='ew', padx=(10, 8), pady=(12, 0))
        self.pick_button = ttk.Button(target, text='Escolher destino', command=self._pick_workbook)
        self.pick_button.grid(row=2, column=3, pady=(12, 0))
        ttk.Label(target, text='Considerar a partir de', style='Card.TLabel').grid(
            row=3, column=0, sticky='w', pady=(12, 0))
        ttk.Entry(target, textvariable=self.cutoff, width=14).grid(
            row=3, column=1, sticky='w', padx=(10, 0), pady=(12, 0))
        ttk.Checkbutton(
            target, text='Marcar novos registros em amarelo (diferença de 1 hora)',
            variable=self.mark_yellow,
        ).grid(row=3, column=2, columnspan=2, sticky='w', pady=(12, 0))

        preview = self._card(shell, '3. Prévia dos novos agendamentos')
        columns = ('date', 'time', 'client', 'technician')
        self.tree = ttk.Treeview(preview, columns=columns, show='headings', height=9)
        headings = {'date': 'Data', 'time': 'Horário', 'client': 'Cliente', 'technician': 'Técnico'}
        widths = {'date': 95, 'time': 75, 'client': 300, 'technician': 300}
        for column in columns:
            self.tree.heading(column, text=headings[column])
            self.tree.column(column, width=widths[column], anchor='w')
        tree_scroll = ttk.Scrollbar(preview, orient='vertical', command=self.tree.yview)
        self.tree.configure(yscrollcommand=tree_scroll.set)
        self.tree.grid(row=1, column=0, columnspan=3, sticky='nsew')
        tree_scroll.grid(row=1, column=3, sticky='ns')
        preview.rowconfigure(1, weight=1)
        self.status = ttk.Label(preview, text='Aguardando a conversa exportada.', style='Muted.TLabel')
        self.status.grid(row=2, column=0, columnspan=4, sticky='w', pady=(8, 0))

    def _build_footer(self):
        footer = tk.Frame(self, bg='#E2EAF2', padx=24, pady=10)
        footer.pack(fill='x', side='bottom')
        tk.Label(footer, text=f'{APP_NAME}  •  {APP_AUTHOR}  •  v{APP_VERSION}',
                 bg='#E2EAF2', fg=COLORS['muted'], font=('Segoe UI', 9)).pack(side='left')
        self.update_button = ttk.Button(
            footer, text='Atualizar planilha', style='Primary.TButton',
            command=self._update, state='disabled')
        self.update_button.pack(side='right')
        ttk.Button(footer, text='Voltar ao menu', command=self._back_to_menu).pack(
            side='right', padx=(0, 10))

    def _pick_workbook(self):
        if self.mode.get() == 'create':
            path = filedialog.asksaveasfilename(
                title='Salvar nova planilha de agendamentos sem placa',
                defaultextension='.xlsx', filetypes=[('Excel', '*.xlsx')],
                initialfile='AGENDAMENTOS SEM PLACA.xlsx')
        else:
            path = filedialog.askopenfilename(
                title='Selecione o controle de agendamentos sem placa',
                filetypes=[('Excel', '*.xlsx *.xlsm')])
        if path:
            self.workbook_path.set(path)
            self._save_preferences()

    def _mode_changed(self):
        creating = self.mode.get() == 'create'
        self.pick_button.config(text='Escolher destino' if creating else 'Selecionar planilha')
        self.update_button.config(text='Criar planilha' if creating else 'Atualizar planilha')

    def _cutoff_date(self):
        try:
            return datetime.strptime(self.cutoff.get().strip(), '%d/%m/%Y').date()
        except ValueError as exc:
            raise ValueError('Informe a data inicial no formato DD/MM/AAAA.') from exc

    def _save_preferences(self):
        save_config({
            'whatsapp_mode': self.whatsapp_mode.get(),
            'workbook': self.workbook_path.get().strip(),
            'mode': self.mode.get(),
        })

    def _open_whatsapp(self):
        if self.worker and self.worker.is_alive():
            return
        self.status.config(text='Abrindo o WhatsApp escolhido...')
        self.worker = threading.Thread(
            target=self._open_whatsapp_worker, args=(self.whatsapp_mode.get(),), daemon=True)
        self.worker.start()

    def _open_whatsapp_worker(self, mode):
        try:
            open_whatsapp(mode)
            message = ('WhatsApp Desktop aberto com a sessão atual.' if mode == 'desktop'
                       else 'WhatsApp Web aberto no navegador padrão.')
            self.events.put(('status', message))
        except Exception as exc:
            self.events.put(('error', exc))

    def _import_exported(self):
        path = filedialog.askopenfilename(
            title='Selecione a conversa exportada',
            filetypes=[('Conversa do WhatsApp', '*.txt *.zip'), ('Texto', '*.txt'), ('ZIP', '*.zip')])
        if not path:
            return
        try:
            text = read_exported_chat(path)
            self.chat_export_path.set(path)
            self._show_parsed(parse_confirmations(text, self._cutoff_date()))
        except Exception as exc:
            messagebox.showerror('Falha na importação', str(exc))

    def _show_parsed(self, parsed):
        self.parsed = parsed
        for item in self.tree.get_children():
            self.tree.delete(item)
        for item in parsed.appointments:
            self.tree.insert('', 'end', values=(
                item.day.strftime('%d/%m/%Y'), item.hour.strftime('%H:%M'),
                item.client, item.technician))
        warning = f' • {len(parsed.warnings)} aviso(s)' if parsed.warnings else ''
        self.status.config(
            text=(f'{len(parsed.appointments)} agendamento(s) válido(s) • '
                  f'{parsed.ignored_old} data(s) anterior(es) ignorada(s){warning}'))
        if parsed.appointments:
            self.update_button.state(['!disabled'])
        else:
            self.update_button.state(['disabled'])
            if parsed.warnings:
                messagebox.showwarning('Nenhum agendamento', '\n'.join(parsed.warnings))

    def _update(self):
        try:
            self._save_preferences()
            if self.mode.get() == 'create':
                result = create_workbook(
                    self.workbook_path.get().strip(), self.parsed, self.mark_yellow.get())
            else:
                result = update_workbook(
                    self.workbook_path.get().strip(), self.parsed, self.mark_yellow.get())
        except Exception as exc:
            messagebox.showerror('Falha na atualização', str(exc))
            return
        play_notification_sound()
        self.update_button.state(['disabled'])
        warning_text = '\n'.join(result.warnings[:5]) or 'Nenhum aviso.'
        backup_text = str(result.backup) if result.backup else 'Não se aplica à criação.'
        removal_text = 'Nenhum arquivo de conversa foi informado.'
        exported = self.chat_export_path.get().strip()
        if exported:
            try:
                delete_exported_chat(exported)
                self.chat_export_path.set('')
                removal_text = 'O arquivo TXT ou ZIP da conversa foi apagado.'
            except OSError as exc:
                removal_text = (
                    'A planilha foi concluída, mas o arquivo da conversa não pôde ser apagado: '
                    f'{exc}')
        messagebox.showwarning(
            'Planilha concluída — revisão necessária',
            f'Novos registros: {result.added}\n'
            f'Já existentes: {result.duplicates}\n'
            f'Datas antigas ignoradas: {result.ignored_old}\n\n'
            f'Backup: {backup_text}\n\n'
            f'{removal_text}\n\n'
            f'Avisos:\n{warning_text}\n\n{REVIEW_NOTICE}',
        )

    def _poll_events(self):
        try:
            while True:
                event = self.events.get_nowait()
                if event[0] == 'status':
                    self.status.config(text=event[1])
                elif event[0] == 'error':
                    self.status.config(text='Não foi possível abrir o WhatsApp.')
                    messagebox.showerror('Falha ao abrir o WhatsApp', str(event[1]))
        except queue.Empty:
            pass
        self.after(120, self._poll_events)

    def _back_to_menu(self):
        if self.worker and self.worker.is_alive():
            messagebox.showwarning('Abertura em andamento', 'Aguarde o WhatsApp abrir.')
            return
        self.destroy()


def run():
    NoPlateWindow().mainloop()


if __name__ == '__main__':
    run()
