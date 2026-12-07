"""Informações compartilhadas pelo AutoPlan Hub."""
from pathlib import Path
import tkinter as tk

APP_NAME = 'AutoPlan Hub'
APP_VERSION = '0.12.0'
APP_AUTHOR = 'Leonardo Aguiar'
REVIEW_NOTICE = (
    'Revise cuidadosamente a planilha gerada ou atualizada antes de entregar, '
    'enviar ou utilizar como versão oficial. Confira se não faltam dados e se '
    'nenhuma informação precisa ser corrigida.'
)
APP_ROOT = Path(__file__).resolve().parent
ICON_PNG = APP_ROOT / 'assets' / 'autoplan-hub-icon.png'
ICON_ICO = APP_ROOT / 'assets' / 'autoplan-hub.ico'
NOTIFICATION_SOUND = APP_ROOT / 'sounds' / '582602__nezuai__ui-sound-3.wav'


class AppWindow(tk.Toplevel):
    """Janela reutilizável pelo menu e executável também de forma isolada."""

    def __init__(self, master=None):
        self._standalone_root = None
        if master is None:
            self._standalone_root = tk.Tk()
            self._standalone_root.withdraw()
            master = self._standalone_root
        super().__init__(master)
        fade_in_window(self)

    def destroy(self):
        standalone_root = self._standalone_root
        super().destroy()
        if standalone_root is not None:
            try:
                standalone_root.destroy()
            except tk.TclError:
                pass


def play_notification_sound():
    """Reproduz o aviso de conclusão sem bloquear a interface."""
    try:
        import winsound
        if not NOTIFICATION_SOUND.is_file():
            return False
        winsound.PlaySound(
            str(NOTIFICATION_SOUND),
            winsound.SND_FILENAME | winsound.SND_ASYNC | winsound.SND_NODEFAULT,
        )
        return True
    except Exception:
        return False


def center_window(window, width, height):
    """Centraliza na área útil do monitor da janela, do pai ou do cursor."""
    window.update_idletasks()
    left = top = 0
    right = window.winfo_screenwidth()
    bottom = window.winfo_screenheight()
    try:
        import win32api
        import win32con
        handle = int(window.winfo_id())
        master = getattr(window, 'master', None)
        if master is not None and master.winfo_viewable():
            monitor = win32api.MonitorFromWindow(
                int(master.winfo_id()), win32con.MONITOR_DEFAULTTONEAREST)
        elif window.winfo_viewable() and window.winfo_x() != 0:
            monitor = win32api.MonitorFromWindow(handle, win32con.MONITOR_DEFAULTTONEAREST)
        else:
            monitor = win32api.MonitorFromPoint(
                win32api.GetCursorPos(), win32con.MONITOR_DEFAULTTONEAREST)
        info = win32api.GetMonitorInfo(monitor)
        left, top, right, bottom = info['Work']
    except Exception:
        pass
    width = min(width, max(320, right - left - 24))
    height = min(height, max(240, bottom - top - 24))
    x = left + max(0, (right - left - width) // 2)
    y = top + max(0, (bottom - top - height) // 2)
    window.geometry(f'{width}x{height}+{x}+{y}')
    window.after_idle(lambda: window.geometry(f'{width}x{height}+{x}+{y}'))


def fade_in_window(window, duration_ms=180, steps=12):
    """Exibe a janela suavemente depois que seus componentes estiverem prontos."""
    try:
        window.attributes('-alpha', 0.0)
    except tk.TclError:
        return

    interval = max(8, duration_ms // steps)

    def advance(step=0):
        try:
            window.attributes('-alpha', min(1.0, step / steps))
            if step < steps:
                window.after(interval, advance, step + 1)
        except tk.TclError:
            pass

    window.after_idle(advance)


def apply_window_icon(window):
    """Aplica o ícone na janela e na barra de tarefas do Windows."""
    try:
        image = tk.PhotoImage(file=str(ICON_PNG))
        window.iconphoto(True, image)
        window._autoplan_icon = image
    except Exception:
        pass


def show_app_notification(parent, title, message, *, kind='info', on_close=None,
                          button_text='Fechar'):
    """Mostra um aviso próprio, sem o som padrão das caixas do Windows."""
    window = tk.Toplevel(parent)
    window.title(title)
    window.configure(bg='#EEF3F8')
    window.resizable(False, False)
    window.transient(parent)
    apply_window_icon(window)
    colors = {'info': '#17365D', 'success': '#2E7D32', 'warning': '#B7791F'}
    accent = colors.get(kind, colors['info'])
    card = tk.Frame(window, bg='white', padx=26, pady=22,
                    highlightbackground='#C9D5E3', highlightthickness=1)
    card.pack(fill='both', expand=True, padx=16, pady=16)
    tk.Label(card, text=title, bg='white', fg=accent,
             font=('Segoe UI', 15, 'bold')).pack(anchor='w')
    tk.Label(card, text=message, bg='white', fg='#334155',
             font=('Segoe UI', 10), justify='left', wraplength=610).pack(
                 anchor='w', fill='x', pady=(10, 18))
    def close():
        window.destroy()
        if on_close:
            on_close()

    button = tk.Button(card, text=button_text, command=close, bg=accent, fg='white',
                       activebackground=accent, activeforeground='white', relief='flat',
                       font=('Segoe UI', 10, 'bold'), padx=22, pady=7)
    button.pack(anchor='e')
    window.update_idletasks()
    height = min(max(window.winfo_reqheight(), 210), 520)
    center_window(window, 680, height)
    fade_in_window(window, 220)
    window.lift()
    button.focus_set()
    window.protocol('WM_DELETE_WINDOW', close)
    return window
    try:
        window.iconbitmap(str(ICON_ICO))
    except Exception:
        pass

