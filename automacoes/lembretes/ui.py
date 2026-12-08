"""Tela de conferência dos lembretes operacionais do dia."""
from __future__ import annotations

import tkinter as tk
from datetime import datetime, timedelta
from tkinter import ttk

from app_info import AppWindow, apply_window_icon, center_window, fade_in_window, show_app_notification
from automacoes.lembretes.service import list_events, remove_event, set_event_status


class ReminderWindow(AppWindow):
    def __init__(self, master=None):
        super().__init__(master)
        self.withdraw()
        self.title('AutoPlan Hub - Lembretes do dia')
        self.configure(bg='#EEF3F8')
        self.minsize(880, 560)
        apply_window_icon(self)
        self._events = {}

        header = tk.Frame(self, bg='#17365D', padx=28, pady=20)
        header.pack(fill='x')
        tk.Label(header, text='Lembretes do dia', bg='#17365D', fg='white',
                 font=('Segoe UI', 22, 'bold')).pack(anchor='w')
        tk.Label(header, text='Confira os atendimentos MT/MS identificados na limpeza diária.',
                 bg='#17365D', fg='#D9EAF7', font=('Segoe UI', 10)).pack(anchor='w', pady=(3, 0))

        body = tk.Frame(self, bg='#EEF3F8', padx=24, pady=18)
        body.pack(fill='both', expand=True)
        toolbar = tk.Frame(body, bg='#EEF3F8')
        toolbar.pack(fill='x', pady=(0, 10))
        self.summary = tk.Label(toolbar, bg='#EEF3F8', fg='#334155', font=('Segoe UI', 10, 'bold'))
        self.summary.pack(side='left')
        ttk.Button(toolbar, text='Atualizar lista', command=self._sync).pack(side='right')

        table_card = tk.Frame(body, bg='white', highlightbackground='#C9D5E3', highlightthickness=1)
        table_card.pack(fill='both', expand=True)
        columns = ('brasilia', 'local', 'client', 'technician', 'status')
        self.table = ttk.Treeview(table_card, columns=columns, show='headings', selectmode='browse')
        headings = {'brasilia': 'Brasília', 'local': 'Planilha MT/MS', 'client': 'Cliente',
                    'technician': 'Técnico / Prestador', 'status': 'Situação'}
        widths = {'brasilia': 85, 'local': 100, 'client': 220, 'technician': 270,
                  'status': 110}
        for column in columns:
            self.table.heading(column, text=headings[column])
            self.table.column(column, width=widths[column], minwidth=70,
                              anchor='center' if column in {'brasilia', 'local', 'status'} else 'w')
        scroll = ttk.Scrollbar(table_card, orient='vertical', command=self.table.yview)
        self.table.configure(yscrollcommand=scroll.set)
        scroll.pack(side='right', fill='y')
        self.table.pack(side='left', fill='both', expand=True)
        self.table.tag_configure('charged', foreground='#2E7D32')
        self.table.tag_configure('cancelled', foreground='#C62828')

        tk.Label(body, text=('Selecione uma linha. “Já cobrado” e “Cancelado” mantêm o histórico, '
                             'mas impedem novos avisos; “Remover” exclui o item desta agenda local.'),
                 bg='#EEF3F8', fg='#64748B', font=('Segoe UI', 9), justify='left').pack(
                     anchor='w', pady=(10, 8))
        actions = tk.Frame(body, bg='#EEF3F8')
        actions.pack(fill='x')
        ttk.Button(actions, text='Já cobrado', command=lambda: self._change('charged')).pack(side='left')
        ttk.Button(actions, text='Cancelado', command=lambda: self._change('cancelled')).pack(side='left', padx=8)
        ttk.Button(actions, text='Voltar para pendente', command=lambda: self._change('pending')).pack(side='left')
        ttk.Button(actions, text='Remover', command=self._remove).pack(side='left', padx=8)
        ttk.Button(actions, text='Voltar ao menu', command=self.destroy).pack(side='right')

        center_window(self, 980, 650)
        self.deiconify()
        fade_in_window(self)
        self._refresh()
        self.after(250, self._sync)

    def _refresh(self):
        for item in self.table.get_children():
            self.table.delete(item)
        events = [item for item in list_events() if item.get('source') == 'amarelo']
        self._events = {item['id']: item for item in events}
        labels = {'pending': 'Pendente', 'charged': 'Já cobrado', 'cancelled': 'Cancelado'}
        for event in events:
            status = event.get('status', 'pending')
            appointment = datetime.fromisoformat(event['appointment_at'])
            self.table.insert('', 'end', iid=event['id'], tags=(status,), values=(
                appointment.strftime('%H:%M'), (appointment - timedelta(hours=1)).strftime('%H:%M'),
                event.get('client', ''), event.get('technician', ''), labels.get(status, status),
            ))
        pending = sum(item.get('status', 'pending') == 'pending' for item in events)
        self.summary.configure(text=f'{len(events)} atendimento(s) hoje  •  {pending} pendente(s)')

    def _selected_id(self):
        selected = self.table.selection()
        if not selected:
            show_app_notification(self, 'Selecione um atendimento',
                                  'Escolha uma linha da tabela antes de usar esta ação.', kind='info')
            return None
        return selected[0]

    def _change(self, status):
        event_id = self._selected_id()
        if event_id and set_event_status(event_id, status):
            self._refresh()

    def _remove(self):
        event_id = self._selected_id()
        if event_id and remove_event(event_id):
            self._refresh()

    def _sync(self):
        self._refresh()
