# -*- coding: utf-8 -*-
"""Menu principal do AutoPlan Hub."""
import subprocess
import sys
import threading
from datetime import datetime, timedelta
import tkinter as tk
from pathlib import Path
from tkinter import messagebox, ttk

from app_info import (APP_AUTHOR, APP_NAME, APP_VERSION, ICON_ICO, ICON_PNG,
                      apply_window_icon, center_window, fade_in_window,
                      play_notification_sound, show_app_notification)
from automacoes.ambiente_trabalho.service import (launch_environment, load_config,
                                                  refresh_startup_installation)
from automacoes.lembretes.service import due_events, mark_notified
from tray import TrayIcon
from atualizacao.service import (UpdatePreferences, fetch_release, is_newer,
                                 load_preferences as load_update_preferences,
                                 prepare_update,
                                 save_preferences as save_update_preferences)

APP_DIR = Path(__file__).resolve().parent


def python_gui_executable():
    """Prefere pythonw no Windows para não abrir uma janela de terminal."""
    current = Path(sys.executable)
    candidate = current.with_name('pythonw.exe')
    return candidate if candidate.is_file() else current


class AutoPlanHub(tk.Tk):
    def __init__(self, start_hidden=False):
        super().__init__()
        self.withdraw()
        self.title('AutoPlan Hub')
        self.minsize(820, 600)
        self.configure(bg='#EEF3F8')
        apply_window_icon(self)

        style = ttk.Style(self)
        try:
            style.theme_use('clam')
        except tk.TclError:
            pass
        style.configure('Hub.TButton', font=('Segoe UI', 12, 'bold'), padding=(18, 14))
        style.configure('Secondary.TButton', font=('Segoe UI', 10), padding=(12, 9))

        header = tk.Frame(self, bg='#17365D', padx=30, pady=24)
        header.pack(fill='x')
        tk.Label(header, text='AutoPlan Hub', bg='#17365D', fg='white',
                 font=('Segoe UI', 25, 'bold')).pack(anchor='w')
        tk.Label(header, text='Central de automações para rotinas operacionais',
                 bg='#17365D', fg='#D9EAF7', font=('Segoe UI', 11)).pack(anchor='w', pady=(3, 0))

        content_area = tk.Frame(self, bg='#EEF3F8')
        content_area.pack(fill='both', expand=True)
        canvas = tk.Canvas(content_area, bg='#EEF3F8', highlightthickness=0)
        self.menu_canvas = canvas
        scrollbar = ttk.Scrollbar(content_area, orient='vertical', command=canvas.yview)
        canvas.configure(yscrollcommand=scrollbar.set)
        scrollbar.pack(side='right', fill='y')
        canvas.pack(side='left', fill='both', expand=True)

        content = tk.Frame(canvas, bg='#EEF3F8', padx=30, pady=18)
        content_window = canvas.create_window((0, 0), window=content, anchor='nw')
        content.bind(
            '<Configure>',
            lambda _event: canvas.configure(scrollregion=canvas.bbox('all')),
        )
        canvas.bind(
            '<Configure>',
            lambda event: canvas.itemconfigure(content_window, width=event.width),
        )

        def scroll_menu(event):
            canvas.yview_scroll(int(-event.delta / 120), 'units')

        canvas.bind('<Enter>', lambda _event: canvas.bind_all('<MouseWheel>', scroll_menu))
        canvas.bind('<Leave>', lambda _event: canvas.unbind_all('<MouseWheel>'))
        self.after_idle(lambda: canvas.yview_moveto(0))
        tk.Label(content, text='Automações disponíveis', bg='#EEF3F8', fg='#1F2937',
                 font=('Segoe UI', 16, 'bold')).pack(anchor='w', pady=(0, 14))

        work_card = tk.Frame(content, bg='white', highlightbackground='#C9D5E3',
                             highlightthickness=1, padx=22, pady=18)
        work_card.pack(fill='x', anchor='n')
        tk.Label(work_card, text='Abrir ambiente de trabalho', bg='white', fg='#17365D',
                 font=('Segoe UI', 15, 'bold')).grid(row=0, column=0, sticky='w')
        tk.Label(work_card,
                 text='Abre os aplicativos, sites e pastas escolhidos e lembra suas preferências.',
                 bg='white', fg='#4B5563', font=('Segoe UI', 10),
                 wraplength=600, justify='left').grid(row=1, column=0, sticky='w', pady=(5, 12))
        work_actions = tk.Frame(work_card, bg='white')
        work_actions.grid(row=0, column=1, rowspan=2, padx=(25, 0))
        ttk.Button(work_actions, text='Abrir', style='Hub.TButton', width=13,
                   command=self.launch_work_environment).pack(side='left')
        ttk.Button(work_actions, text='Configurar', style='Hub.TButton', width=13,
                   command=self.open_work_environment).pack(side='left', padx=(8, 0))
        work_card.columnconfigure(0, weight=1)

        reminders_card = tk.Frame(content, bg='white', highlightbackground='#C9D5E3',
                                  highlightthickness=1, padx=22, pady=18)
        reminders_card.pack(fill='x', anchor='n', pady=(14, 0))
        tk.Label(reminders_card, text='Lembretes do dia', bg='white', fg='#17365D',
                 font=('Segoe UI', 15, 'bold')).grid(row=0, column=0, sticky='w')
        tk.Label(reminders_card,
                 text='Confira os MT/MS amarelos e marque o que já foi cobrado ou cancelado.',
                 bg='white', fg='#4B5563', font=('Segoe UI', 10),
                 wraplength=600, justify='left').grid(row=1, column=0, sticky='w', pady=(5, 12))
        ttk.Button(reminders_card, text='Abrir lembretes', style='Hub.TButton',
                   command=self.open_reminders).grid(row=0, column=1, rowspan=2, padx=(25, 0))
        reminders_card.columnconfigure(0, weight=1)

        card = tk.Frame(content, bg='white', highlightbackground='#C9D5E3',
                        highlightthickness=1, padx=22, pady=20)
        card.pack(fill='x', anchor='n', pady=(14, 0))
        tk.Label(card, text='Consolidador de Planilha Mãe', bg='white', fg='#17365D',
                 font=('Segoe UI', 15, 'bold')).grid(row=0, column=0, sticky='w')
        tk.Label(card,
                 text='Consolida planilhas diárias, reúne inconformidades e atualiza o Painel.',
                 bg='white', fg='#4B5563', font=('Segoe UI', 10),
                 wraplength=600, justify='left').grid(row=1, column=0, sticky='w', pady=(5, 14))
        ttk.Button(card, text='Abrir automação', style='Hub.TButton',
                   command=self.open_consolidator).grid(row=0, column=1, rowspan=2, padx=(25, 0))
        card.columnconfigure(0, weight=1)

        rank_card = tk.Frame(content, bg='white', highlightbackground='#C9D5E3',
                             highlightthickness=1, padx=22, pady=20)
        rank_card.pack(fill='x', anchor='n', pady=(14, 0))
        tk.Label(rank_card, text='Gerador de Planilha Rank', bg='white', fg='#17365D',
                 font=('Segoe UI', 15, 'bold')).grid(row=0, column=0, sticky='w')
        tk.Label(rank_card,
                 text='Gera rankings, ocorrências, análises por cliente e painéis de supervisão.',
                 bg='white', fg='#4B5563', font=('Segoe UI', 10),
                 wraplength=600, justify='left').grid(row=1, column=0, sticky='w', pady=(5, 14))
        ttk.Button(rank_card, text='Abrir automação', style='Hub.TButton',
                   command=self.open_rank).grid(row=0, column=1, rowspan=2, padx=(25, 0))
        rank_card.columnconfigure(0, weight=1)

        cleanup_card = tk.Frame(content, bg='white', highlightbackground='#C9D5E3',
                                highlightthickness=1, padx=22, pady=20)
        cleanup_card.pack(fill='x', anchor='n', pady=(14, 0))
        tk.Label(cleanup_card, text='Limpeza de planilhas diárias', bg='white', fg='#17365D',
                 font=('Segoe UI', 15, 'bold')).grid(row=0, column=0, sticky='w')
        tk.Label(
            cleanup_card,
            text=('Limpa e prepara a planilha diária de Logística. Os modelos Raízen e SPTrans '
                  'permanecem disponíveis como próximas etapas.'),
            bg='white', fg='#4B5563', font=('Segoe UI', 10),
            wraplength=600, justify='left',
        ).grid(row=1, column=0, sticky='w', pady=(5, 14))
        ttk.Button(cleanup_card, text='Abrir automação', style='Hub.TButton',
                   command=self.open_cleanup).grid(row=0, column=1, rowspan=2, padx=(25, 0))
        cleanup_card.columnconfigure(0, weight=1)

        planned = tk.Frame(content, bg='#EEF3F8')
        planned.pack(fill='x', anchor='n', pady=(14, 0))
        planned.columnconfigure(0, weight=1)

        location_card = tk.Frame(planned, bg='#F8FAFC', highlightbackground='#C9D5E3',
                                 highlightthickness=1, padx=18, pady=14)
        location_card.grid(row=0, column=0, sticky='nsew')
        tk.Label(location_card, text='Auditoria de localização', bg='#F8FAFC', fg='#526273',
                 font=('Segoe UI', 12, 'bold')).pack(anchor='w')
        tk.Label(location_card,
                 text='Auditar alterações de localização em atendimentos já finalizados.',
                 bg='#F8FAFC', fg='#64748B', font=('Segoe UI', 9),
                 wraplength=330, justify='left').pack(anchor='w', pady=(4, 10))
        ttk.Button(location_card, text='Em desenvolvimento', state='disabled').pack(anchor='w')

        footer = tk.Frame(self, bg='#E3EAF2', padx=20, pady=9)
        footer.pack(fill='x', side='bottom')
        tk.Label(footer, text=f'{APP_NAME}  •  Desenvolvido por {APP_AUTHOR}  •  Versão {APP_VERSION}', bg='#E3EAF2', fg='#526273',
                 font=('Segoe UI', 9)).pack(side='left')
        ttk.Button(footer, text='Minimizar', style='Secondary.TButton',
                   command=self.confirm_minimize_to_tray).pack(side='right')
        ttk.Button(footer, text='?', width=3, style='Secondary.TButton',
                   command=self.open_help).pack(side='right', padx=(0, 10))
        self.update_button = tk.Button(
            footer, text='Verificando atualização...', font=('Segoe UI', 8, 'bold'),
            bg='#D7E0EA', fg='#334155', activebackground='#C9D5E3',
            disabledforeground='#526273', relief='flat', padx=10, pady=5,
            cursor='arrow', state='disabled',
        )
        self.update_button.pack(side='right', padx=(0, 10))
        self.available_release = None
        self.child_process = None
        self.child_window = None
        self._update_check_running = False
        self._update_check_job = None
        self.update_prompt = None
        self._reminder_check_running = False
        center_window(self, 920, 700)
        self.tray = TrayIcon(self, ICON_ICO, self.restore_from_tray, self.exit_application)
        self.tray.start()
        self.protocol('WM_DELETE_WINDOW', self.confirm_minimize_to_tray)
        self.bind('<Unmap>', self._on_unmap, add='+')
        if not start_hidden:
            self.deiconify()
            fade_in_window(self)
        self.after(1000, self.check_for_update)
        self.after(3000, self.check_operational_reminders)

    def _on_unmap(self, _event=None):
        try:
            if self.state() == 'iconic':
                self.after(20, self.withdraw)
        except tk.TclError:
            pass

    def check_operational_reminders(self):
        if self._reminder_check_running:
            return
        config = load_config()
        if not config.reminders_enabled:
            self.after(60 * 1000, self.check_operational_reminders)
            return
        self._reminder_check_running = True
        threading.Thread(
            target=self._reminder_worker,
            args=(config,),
            daemon=True,
        ).start()

    def _reminder_worker(self, config):
        try:
            sources = set()
            if config.yellow_reminders_enabled:
                sources.add('amarelo')
            reminders = due_events(sources)
            self.after(0, self._finish_reminder_check, reminders)
        except Exception:
            self.after(0, self._finish_reminder_check, [])

    def _finish_reminder_check(self, reminders):
        self._reminder_check_running = False
        if reminders:
            mark_notified(reminders)
            play_notification_sound()
            lines = []
            for item in reminders[:8]:
                source = 'Planilha amarela MT/MS'
                appointment_value = datetime.fromisoformat(item['appointment_at'])
                appointment = appointment_value.strftime('%H:%M')
                local_time = (appointment_value - timedelta(hours=1)).strftime('%H:%M')
                lines.append(
                    f'• {appointment} Brasília / {local_time} MT-MS — {item["client"]}\n'
                    f'  Técnico: {item["technician"]} | Origem: {source}'
                )
            if len(reminders) > 8:
                lines.append(f'• E mais {len(reminders) - 8} atendimento(s).')
            show_app_notification(
                self,
                'Hora de cobrar os atendimentos',
                'Faltam cerca de 30 minutos:\n\n' + '\n'.join(lines),
                kind='warning',
                button_text='Entendi',
            )
        self.after(60 * 1000, self.check_operational_reminders)

    def minimize_to_tray(self):
        self.withdraw()

    def confirm_minimize_to_tray(self):
        show_app_notification(
            self, 'AutoPlan Hub continuará ativo',
            'O programa será minimizado para a bandeja do Windows.\n\n'
            'Para abrir novamente, clique no ícone do AutoPlan Hub na área de ícones ocultos. '
            'Para encerrar de verdade, clique com o botão direito no ícone e escolha Sair.',
            kind='info', on_close=self.minimize_to_tray, button_text='Entendi')

    def restore_from_tray(self):
        self.deiconify()
        self.state('normal')
        center_window(self, 920, 700)
        self.lift()
        self.focus_force()

    def exit_application(self):
        try:
            self.tray.stop()
        finally:
            self.destroy()

    def check_for_update(self):
        if self._update_check_running:
            return
        self._update_check_running = True
        self.update_button.configure(
            text='Verificando...', state='disabled', bg='#D7E0EA', fg='#526273', cursor='arrow')
        threading.Thread(target=self._check_update_worker, daemon=True).start()

    def _schedule_next_update_check(self):
        self._update_check_running = False
        if self._update_check_job is not None:
            self.after_cancel(self._update_check_job)
        self._update_check_job = self.after(60 * 60 * 1000, self.check_for_update)

    def _check_update_worker(self):
        try:
            release = fetch_release()
            self.after(0, self._show_update_result, release, None)
        except Exception as exc:
            self.after(0, self._show_update_result, None, exc)

    def _show_update_result(self, release, error):
        self._schedule_next_update_check()
        if error:
            self.update_button.configure(
                text='Verificação indisponível', state='disabled', bg='#B7791F', fg='white',
                disabledforeground='white', cursor='arrow', command=lambda: None)
            return
        if is_newer(release):
            self.available_release = release
            self.update_button.configure(
                text=f'Baixar v{release.version}', state='normal', bg='#C62828', fg='white',
                activebackground='#A61B1B', cursor='hand2', command=self.download_update)
            if load_update_preferences().ignored_version != release.version:
                self._show_update_prompt(release)
            return
        self.available_release = None
        self.update_button.configure(
            text=f'Versão {APP_VERSION} atual', state='disabled', bg='#2E7D32', fg='white',
            disabledforeground='white', cursor='arrow', command=lambda: None)

    def _show_update_prompt(self, release):
        if self.update_prompt is not None and self.update_prompt.winfo_exists():
            return
        window = tk.Toplevel(self)
        self.update_prompt = window
        window.title('Atualização disponível')
        window.configure(bg='#EEF3F8')
        window.resizable(False, False)
        window.transient(self)
        window.grab_set()
        apply_window_icon(window)
        card = tk.Frame(window, bg='white', padx=28, pady=24,
                        highlightbackground='#C9D5E3', highlightthickness=1)
        card.pack(fill='both', expand=True, padx=18, pady=18)
        tk.Label(card, text='Nova versão disponível', bg='white', fg='#17365D',
                 font=('Segoe UI', 17, 'bold')).pack(anchor='w')
        tk.Label(card, text=f'O AutoPlan Hub {release.version} já está disponível.\nO que deseja fazer?',
                 bg='white', fg='#334155', font=('Segoe UI', 10), justify='left').pack(
                     anchor='w', pady=(8, 18))
        actions = tk.Frame(card, bg='white')
        actions.pack(fill='x')
        ttk.Button(actions, text='Atualizar agora', style='Primary.TButton',
                   command=lambda: self._prompt_update_now(window)).pack(side='left')
        ttk.Button(actions, text='Lembrar mais tarde',
                   command=window.destroy).pack(side='left', padx=8)
        ttk.Button(actions, text='Ficar nesta versão',
                   command=lambda: self._ignore_release(window, release.version)).pack(side='left')
        center_window(window, 580, 250)
        fade_in_window(window)
        window.protocol('WM_DELETE_WINDOW', window.destroy)

    def _prompt_update_now(self, window):
        window.destroy()
        self.download_update(confirm=False)

    def _ignore_release(self, window, version):
        save_update_preferences(UpdatePreferences(ignored_version=version))
        window.destroy()

    def download_update(self, confirm=True):

        release = self.available_release
        if release is None:
            return
        if confirm and not messagebox.askyesno(
            'Atualizar AutoPlan Hub',
            f'Baixar e instalar o AutoPlan Hub {release.version}?\n\n'
            'O programa será fechado, o executável antigo será removido e a nova versão será aberta.',
        ):
            return
        self.update_button.configure(
            text='Baixando...', state='disabled', bg='#C62828', fg='white', cursor='arrow')
        threading.Thread(target=self._download_update_worker, args=(release,), daemon=True).start()

    def _download_update_worker(self, release):
        try:
            target = prepare_update(release)
            self.after(0, self._finish_update, target, None)
        except Exception as exc:
            self.after(0, self._finish_update, None, exc)

    def _finish_update(self, target, error):
        if error:
            self.update_button.configure(
                text=f'Baixar v{self.available_release.version}', state='normal',
                bg='#C62828', fg='white', cursor='hand2', command=self.download_update)
            messagebox.showerror('Falha na atualização', str(error))
            return
        show_app_notification(
            self, 'Atualização preparada',
            f'A nova versão será instalada em:\n{target}\n\nO AutoPlan Hub será reiniciado.',
            kind='success', on_close=self.exit_application, button_text='Reiniciar')

    def open_work_environment(self):
        module = APP_DIR / 'automacoes' / 'ambiente_trabalho' / 'ui.py'
        if not getattr(sys, 'frozen', False) and not module.is_file():
            messagebox.showerror('Recurso não encontrado',
                                 'O módulo do Ambiente de Trabalho não foi encontrado.')
            return
        try:
            from automacoes.ambiente_trabalho.ui import WorkEnvironmentWindow
            self._open_child_window(WorkEnvironmentWindow)
        except Exception as exc:
            messagebox.showerror('Não foi possível abrir', f'Falha ao abrir o ambiente de trabalho:\n{exc}')

    def launch_work_environment(self):
        try:
            successes, failures = launch_environment(load_config())
        except Exception as exc:
            messagebox.showerror('Não foi possível abrir', f'Falha ao abrir o ambiente de trabalho:\n{exc}')
            return
        if failures:
            show_app_notification(
                self, 'Ambiente aberto com avisos',
                'Itens abertos:\n- ' + ('\n- '.join(successes) if successes else 'Nenhum') +
                '\n\nNão foi possível abrir:\n- ' + '\n- '.join(failures), kind='warning')

    def open_consolidator(self):
        module = APP_DIR / 'automacoes' / 'planilha_mae' / 'ui.py'
        if not getattr(sys, 'frozen', False) and not module.is_file():
            messagebox.showerror('Automação não encontrada',
                                 'O módulo do Consolidador de Planilha Mãe não foi encontrado.')
            return
        try:
            from automacoes.planilha_mae.ui import ConsolidatorWindow
            self._open_child_window(ConsolidatorWindow)
        except Exception as exc:
            messagebox.showerror('Não foi possível abrir', f'Falha ao abrir a automação:\n{exc}')

    def open_rank(self):
        module = APP_DIR / 'automacoes' / 'planilha_rank' / 'ui.py'
        if not getattr(sys, 'frozen', False) and not module.is_file():
            messagebox.showerror('Automação não encontrada',
                                 'O módulo do Gerador de Planilha Rank não foi encontrado.')
            return
        try:
            from automacoes.planilha_rank.ui import RankWindow
            self._open_child_window(RankWindow)
        except Exception as exc:
            messagebox.showerror('Não foi possível abrir', f'Falha ao abrir a automação:\n{exc}')

    def open_cleanup(self):
        module = APP_DIR / 'automacoes' / 'limpeza_planilhas' / 'ui.py'
        if not getattr(sys, 'frozen', False) and not module.is_file():
            messagebox.showerror('Automação não encontrada',
                                 'O módulo de Limpeza de planilhas diárias não foi encontrado.')
            return
        try:
            from automacoes.limpeza_planilhas.ui import CleanupWindow
            self._open_child_window(CleanupWindow)
        except Exception as exc:
            messagebox.showerror('Não foi possível abrir', f'Falha ao abrir a automação:\n{exc}')

    def open_reminders(self):
        try:
            from automacoes.lembretes.ui import ReminderWindow
            self._open_child_window(ReminderWindow)
        except Exception as exc:
            messagebox.showerror('Não foi possível abrir', f'Falha ao abrir os lembretes:\n{exc}')

    def open_help(self):
        try:
            from automacoes.ajuda.ui import HelpWindow
            self._open_child_window(HelpWindow)
        except Exception as exc:
            messagebox.showerror('Não foi possível abrir', f'Falha ao abrir a ajuda:\n{exc}')

    def _launch_module(self, module, frozen_argument):
        if getattr(sys, 'frozen', False):
            command = [sys.executable, frozen_argument]
        else:
            command = [str(python_gui_executable()), '-m', module]
        self.child_process = subprocess.Popen(command, cwd=str(APP_DIR))
        self.withdraw()
        self.after(250, self._wait_for_child)

    def _open_child_window(self, window_class):
        window = window_class(self)
        self.child_window = window
        self.withdraw()
        window.lift()
        window.focus_force()
        self.after(120, self._wait_for_child_window)

    def _wait_for_child_window(self):
        try:
            exists = self.child_window is not None and self.child_window.winfo_exists()
        except tk.TclError:
            exists = False
        if exists:
            self.after(120, self._wait_for_child_window)
            return
        self.child_window = None
        self.menu_canvas.yview_moveto(0)
        self.deiconify()
        self.lift()
        self.focus_force()

    def _wait_for_child(self):
        if self.child_process is not None and self.child_process.poll() is None:
            self.after(250, self._wait_for_child)
            return
        self.child_process = None
        self.menu_canvas.yview_moveto(0)
        self.deiconify()
        self.lift()
        self.focus_force()


def show_splash(root, on_finished):
    """Apresenta a marca suavemente antes de abrir o menu."""
    splash = tk.Toplevel(root)
    splash.overrideredirect(True)
    splash.configure(bg='#17365D')
    splash.attributes('-topmost', True)
    frame = tk.Frame(splash, bg='#17365D', padx=54, pady=42)
    frame.pack(fill='both', expand=True)
    try:
        image = tk.PhotoImage(file=str(ICON_PNG))
        image = image.subsample(max(1, image.width() // 150), max(1, image.height() // 150))
        label = tk.Label(frame, image=image, bg='#17365D')
        label.image = image
        label.pack(pady=(0, 14))
    except Exception:
        pass
    tk.Label(frame, text=APP_NAME, bg='#17365D', fg='white',
             font=('Segoe UI', 25, 'bold')).pack()
    tk.Label(frame, text='Preparando suas automações...', bg='#17365D', fg='#D9EAF7',
             font=('Segoe UI', 10)).pack(pady=(7, 0))
    center_window(splash, 430, 330)
    splash.attributes('-alpha', 0.0)

    def fade_in(step=0):
        if not splash.winfo_exists():
            return
        splash.attributes('-alpha', min(1.0, step / 20))
        if step < 20:
            splash.after(30, fade_in, step + 1)
        else:
            splash.after(500, fade_out, 20)

    def fade_out(step):
        if not splash.winfo_exists():
            return
        splash.attributes('-alpha', max(0.0, step / 20))
        if step > 0:
            splash.after(22, fade_out, step - 1)
        else:
            splash.destroy()
            on_finished()

    splash.after(30, fade_in)


def run():
    argument = sys.argv[1] if len(sys.argv) > 1 else ''
    if argument == '--auto-ambiente':
        config = load_config()
        if config.open_environment_on_startup:
            launch_environment(config)
        AutoPlanHub(start_hidden=True).mainloop()
    elif argument == '--ambiente-trabalho':
        from automacoes.ambiente_trabalho.ui import WorkEnvironmentWindow
        WorkEnvironmentWindow().mainloop()
    elif argument == '--planilha-mae':
        from automacoes.planilha_mae.ui import ConsolidatorWindow
        ConsolidatorWindow().mainloop()
    elif argument == '--planilha-rank':
        from automacoes.planilha_rank.ui import RankWindow
        RankWindow().mainloop()
    elif argument == '--limpeza-planilhas':
        from automacoes.limpeza_planilhas.ui import CleanupWindow
        CleanupWindow().mainloop()
    elif argument == '--ajuda':
        from automacoes.ajuda.ui import HelpWindow
        HelpWindow().mainloop()
    else:
        config = load_config()
        if config.start_with_windows:
            try:
                refresh_startup_installation()
            except OSError:
                pass
        app = AutoPlanHub(start_hidden=True)
        show_splash(app, app.restore_from_tray)
        app.mainloop()


if __name__ == '__main__':
    run()

