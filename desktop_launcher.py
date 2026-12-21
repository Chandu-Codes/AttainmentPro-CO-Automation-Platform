"""
Standalone Windows Desktop Launcher for AttainmentPro.

Starts an offline local Waitress WSGI server hosting the Django + OpenPyXL +
scikit-learn platform, ensures SQLite migrations and initial admin user exist
under %LOCALAPPDATA%\\AttainmentPro, and opens the application in a standalone
desktop app window.
"""

import os
import sys
import time
import socket
import shutil
import traceback
import threading
import subprocess
import webbrowser
import urllib.request
from pathlib import Path


_NO_PROXY_OPENER = urllib.request.build_opener(urllib.request.ProxyHandler({}))


def _get_data_dir():
    base = Path(os.environ.get('LOCALAPPDATA') or Path.home()) / 'AttainmentPro'
    base.mkdir(parents=True, exist_ok=True)
    return base


def _setup_logging(data_dir):
    log_path = data_dir / 'attainmentpro.log'
    try:
        if log_path.exists() and log_path.stat().st_size > 2 * 1024 * 1024:
            log_path.unlink(missing_ok=True)
        log_file = open(log_path, 'a', encoding='utf-8', buffering=1)
        if sys.stdout is None:
            sys.stdout = log_file
        if sys.stderr is None:
            sys.stderr = log_file
        return log_file
    except Exception:
        return None


def _is_health_ok(port, timeout=1.0):
    try:
        with _NO_PROXY_OPENER.open(f'http://127.0.0.1:{port}/healthz/', timeout=timeout) as resp:
            return resp.status == 200
    except Exception:
        return False


def _pick_port(preferred=8765):
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
        if s.connect_ex(('127.0.0.1', preferred)) != 0:
            return preferred
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
        s.bind(('127.0.0.1', 0))
        return s.getsockname()[1]


def _find_app_browser():
    candidates = [
        Path(os.environ.get('PROGRAMFILES(X86)', r'C:\Program Files (x86)')) / 'Microsoft' / 'Edge' / 'Application' / 'msedge.exe',
        Path(os.environ.get('PROGRAMFILES', r'C:\Program Files')) / 'Microsoft' / 'Edge' / 'Application' / 'msedge.exe',
        Path(os.environ.get('LOCALAPPDATA', '')) / 'Microsoft' / 'Edge' / 'Application' / 'msedge.exe',
        Path(os.environ.get('PROGRAMFILES', r'C:\Program Files')) / 'Google' / 'Chrome' / 'Application' / 'chrome.exe',
        Path(os.environ.get('PROGRAMFILES(X86)', r'C:\Program Files (x86)')) / 'Google' / 'Chrome' / 'Application' / 'chrome.exe',
    ]
    for path in candidates:
        if path.exists():
            return str(path)
    for exe in ('msedge', 'chrome'):
        found = shutil.which(exe)
        if found:
            return found
    return None


def _cleanup_stale_profiles(data_dir):
    for p in data_dir.glob('ui_profile_*'):
        if p.is_dir():
            shutil.rmtree(p, ignore_errors=True)


def _show_error_dialog(title, message):
    try:
        import ctypes
        ctypes.windll.user32.MessageBoxW(0, str(message), str(title), 0x10)
    except Exception:
        print(f'{title}: {message}')


def _keep_alive_dialog(url, port):
    try:
        import tkinter as tk
        root = tk.Tk()
        root.title('AttainmentPro Desktop')
        root.geometry('430x165')
        root.resizable(False, False)
        tk.Label(
            root,
            text=f'AttainmentPro server is running locally at:\n{url}\n\nKeep this window open while using the app.\nClose this window to stop AttainmentPro.',
            justify='center',
            pady=14,
        ).pack()
        btn_frame = tk.Frame(root)
        btn_frame.pack(pady=4)
        tk.Button(btn_frame, text='Open AttainmentPro', command=lambda: webbrowser.open(url), width=18).pack(side='left', padx=6)
        tk.Button(btn_frame, text='Exit App', command=root.destroy, width=12).pack(side='left', padx=6)
        root.mainloop()
    except Exception:
        while _is_health_ok(port, timeout=1.0):
            time.sleep(5)


def _launch_ui_window(url, data_dir, port, owns_server=True):
    browser_exe = _find_app_browser()
    if browser_exe:
        _cleanup_stale_profiles(data_dir)
        # Isolated per-session profile ensures Edge/Chrome does not forward to another process and exit early
        profile_dir = data_dir / f'ui_profile_{os.getpid()}'
        profile_dir.mkdir(parents=True, exist_ok=True)
        cmd = [
            browser_exe,
            f'--app={url}',
            f'--user-data-dir={profile_dir}',
            '--new-window',
            '--window-size=1360,860',
            '--no-first-run',
            '--no-default-browser-check',
            '--disable-background-mode',
        ]
        try:
            t_launch = time.time()
            proc = subprocess.Popen(cmd)
            if not owns_server:
                return
            proc.wait()
            elapsed = time.time() - t_launch
            shutil.rmtree(profile_dir, ignore_errors=True)
            # If the browser handed off to an existing background process (< 3s), keep the local server alive
            if elapsed < 3.0:
                _keep_alive_dialog(url, port)
            return
        except Exception as exc:
            print(f'App window launch fallback triggered: {exc}')

    webbrowser.open(url)
    if owns_server:
        _keep_alive_dialog(url, port)


def main():
    data_dir = _get_data_dir()
    _setup_logging(data_dir)

    # Reuse existing running desktop server if active on 8765
    if _is_health_ok(8765, timeout=0.8):
        _launch_ui_window('http://127.0.0.1:8765/', data_dir, 8765, owns_server=False)
        return

    port = _pick_port(8765)
    os.environ.setdefault('DJANGO_SETTINGS_MODULE', 'config.settings')
    os.environ.setdefault('DEBUG', 'False')
    os.environ['ATTAINMENTPRO_LOCAL_PORT'] = str(port)

    server_error = []

    try:
        import django
        from django.core.management import call_command
        from django.core.wsgi import get_wsgi_application

        django.setup()
        call_command('migrate', interactive=False, verbosity=0)

        from django.contrib.auth import get_user_model
        from apps.core.models import UserProfile
        User = get_user_model()
        if User.objects.count() == 0:
            u = User.objects.create_superuser('admin', 'admin@attainmentpro.com', 'admin123')
            UserProfile.objects.get_or_create(user=u, defaults={'role': 'Administrator'})

        application = get_wsgi_application()

        from waitress import serve

        def _run_server():
            try:
                serve(application, host='127.0.0.1', port=port, threads=6, _quiet=True)
            except Exception:
                server_error.append(traceback.format_exc())
                print(server_error[-1], flush=True)

        server_thread = threading.Thread(target=_run_server, daemon=True)
        server_thread.start()
    except Exception:
        err = traceback.format_exc()
        print(err, flush=True)
        _show_error_dialog(
            'AttainmentPro Startup Error',
            f'AttainmentPro could not start.\n\nSee log file:\n{data_dir / "attainmentpro.log"}',
        )
        return

    url = f'http://127.0.0.1:{port}/'
    ready = False
    for _ in range(200):  # Wait up to 30 seconds for local WSGI server bind
        if server_error:
            break
        if _is_health_ok(port, timeout=0.5):
            ready = True
            break
        time.sleep(0.15)

    if not ready:
        _show_error_dialog(
            'AttainmentPro Server Timeout',
            f'Local server failed to become ready on {url}.\n\nCheck log:\n{data_dir / "attainmentpro.log"}',
        )
        return

    if os.environ.get('ATTAINMENTPRO_NO_BROWSER') == '1':
        while True:
            time.sleep(1)
    else:
        _launch_ui_window(url, data_dir, port, owns_server=True)


if __name__ == '__main__':
    main()
