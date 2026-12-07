"""Ícone de bandeja nativo do Windows para o AutoPlan Hub."""
from __future__ import annotations

import threading


class TrayIcon:
    def __init__(self, root, icon_path, on_restore, on_exit):
        self.root = root
        self.icon_path = str(icon_path)
        self.on_restore = on_restore
        self.on_exit = on_exit
        self._thread = None
        self._hwnd = None
        self._ready = threading.Event()

    def start(self):
        if self._thread and self._thread.is_alive():
            return
        self._thread = threading.Thread(target=self._run, daemon=True)
        self._thread.start()
        self._ready.wait(1.5)

    def stop(self):
        hwnd = self._hwnd
        if hwnd:
            try:
                import win32con
                import win32gui
                win32gui.PostMessage(hwnd, win32con.WM_CLOSE, 0, 0)
            except Exception:
                pass

    def _tk(self, callback):
        try:
            self.root.after(0, callback)
        except Exception:
            pass

    def _run(self):
        try:
            import win32api
            import win32con
            import win32gui
        except Exception:
            self._ready.set()
            return

        taskbar_created = win32gui.RegisterWindowMessage('TaskbarCreated')
        callback_message = win32con.WM_USER + 20

        def add_icon(hwnd):
            try:
                icon = win32gui.LoadImage(
                    0, self.icon_path, win32con.IMAGE_ICON, 0, 0,
                    win32con.LR_LOADFROMFILE | win32con.LR_DEFAULTSIZE,
                )
            except Exception:
                icon = win32gui.LoadIcon(0, win32con.IDI_APPLICATION)
            data = (hwnd, 0, win32gui.NIF_ICON | win32gui.NIF_MESSAGE | win32gui.NIF_TIP,
                    callback_message, icon, 'AutoPlan Hub')
            win32gui.Shell_NotifyIcon(win32gui.NIM_ADD, data)

        def window_proc(hwnd, msg, wparam, lparam):
            if msg == taskbar_created:
                add_icon(hwnd)
                return 0
            if msg == callback_message:
                if lparam in (win32con.WM_LBUTTONUP, win32con.WM_LBUTTONDBLCLK):
                    self._tk(self.on_restore)
                elif lparam == win32con.WM_RBUTTONUP:
                    menu = win32gui.CreatePopupMenu()
                    win32gui.AppendMenu(menu, win32con.MF_STRING, 1001, 'Abrir AutoPlan Hub')
                    win32gui.AppendMenu(menu, win32con.MF_SEPARATOR, 0, '')
                    win32gui.AppendMenu(menu, win32con.MF_STRING, 1002, 'Sair')
                    x, y = win32api.GetCursorPos()
                    win32gui.SetForegroundWindow(hwnd)
                    command = win32gui.TrackPopupMenu(
                        menu, win32con.TPM_LEFTALIGN | win32con.TPM_RETURNCMD,
                        x, y, 0, hwnd, None,
                    )
                    win32gui.DestroyMenu(menu)
                    if command == 1001:
                        self._tk(self.on_restore)
                    elif command == 1002:
                        self._tk(self.on_exit)
                return 0
            if msg == win32con.WM_CLOSE:
                try:
                    win32gui.Shell_NotifyIcon(win32gui.NIM_DELETE, (hwnd, 0))
                except Exception:
                    pass
                win32gui.DestroyWindow(hwnd)
                return 0
            if msg == win32con.WM_DESTROY:
                win32gui.PostQuitMessage(0)
                return 0
            return win32gui.DefWindowProc(hwnd, msg, wparam, lparam)

        class_name = f'AutoPlanHubTray_{id(self)}'
        wc = win32gui.WNDCLASS()
        wc.hInstance = win32api.GetModuleHandle(None)
        wc.lpszClassName = class_name
        wc.lpfnWndProc = window_proc
        atom = win32gui.RegisterClass(wc)
        hwnd = win32gui.CreateWindow(atom, class_name, 0, 0, 0, 0, 0,
                                     0, 0, wc.hInstance, None)
        self._hwnd = hwnd
        add_icon(hwnd)
        self._ready.set()
        win32gui.PumpMessages()
        self._hwnd = None

