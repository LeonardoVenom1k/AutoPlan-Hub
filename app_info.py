"""Informações compartilhadas pelo AutoPlan Hub."""
from pathlib import Path
import tkinter as tk

APP_NAME = 'AutoPlan Hub'
APP_VERSION = '0.11.1'
APP_AUTHOR = 'Leonardo Aguiar'
REVIEW_NOTICE = (
    'Revise cuidadosamente a planilha gerada ou atualizada antes de entregar, '
    'enviar ou utilizar como versão oficial. Confira se não faltam dados e se '
    'nenhuma informação precisa ser corrigida.'
)
APP_ROOT = Path(__file__).resolve().parent
ICON_PNG = APP_ROOT / 'assets' / 'autoplan-hub-icon.png'
ICON_ICO = APP_ROOT / 'assets' / 'autoplan-hub.ico'
NOTIFICATION_SOUND = APP_ROOT / 'sounds' / '872716__heyheytheree__notify-sci-fi-ui-sfx-free.wav'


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
    """Centraliza uma janela na tela principal."""
    window.update_idletasks()
    x = max(0, (window.winfo_screenwidth() - width) // 2)
    y = max(0, (window.winfo_screenheight() - height) // 2)
    window.geometry(f'{width}x{height}+{x}+{y}')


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
    try:
        window.iconbitmap(str(ICON_ICO))
    except Exception:
        pass

