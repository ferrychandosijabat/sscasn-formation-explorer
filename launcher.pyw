"""
SSCASN Explorer Desktop Launcher (Tanpa Terminal / Zero Console Window)
Menjalankan server lokal Streamlit di latar belakang, membuka browser otomatis
begitu server siap, dan menyediakan panel kontrol mini untuk membuka ulang browser,
memasang shortcut di Desktop, atau mematikan server dengan bersih.
"""

from __future__ import annotations

import os
import subprocess
import sys
import threading
import time
import tkinter as tk
from tkinter import messagebox
import urllib.request
import webbrowser
from pathlib import Path

PROJECT_DIR = Path(__file__).resolve().parent
APP_SCRIPT = PROJECT_DIR / "src" / "app.py"
ICON_PATH = PROJECT_DIR / "src" / "assets" / "sscasn_icon.ico"
VENV_STREAMLIT = PROJECT_DIR / ".venv" / "Scripts" / "streamlit.exe"
VENV_PYTHONW = PROJECT_DIR / ".venv" / "Scripts" / "pythonw.exe"

PORT = 8501
APP_URL = f"http://localhost:{PORT}"
HEALTH_URL = f"http://127.0.0.1:{PORT}/_stcore/health"

CREATE_NO_WINDOW = getattr(subprocess, "CREATE_NO_WINDOW", 0x08000000)


def is_server_healthy(timeout: float = 1.0) -> bool:
    """Memeriksa apakah server Streamlit sudah merespons di port lokal."""
    try:
        with urllib.request.urlopen(HEALTH_URL, timeout=timeout) as resp:
            return resp.status == 200
    except Exception:
        return False


class SSCASNLauncherApp:
    """Jendela kontrol ringan untuk menyalakan & mematikan SSCASN Explorer tanpa terminal."""

    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.proc: subprocess.Popen[bytes] | None = None
        self.external_server = False
        self.stopping = False

        self.root.title("SSCASN Explorer")
        self.root.geometry("430x235")
        self.root.resizable(False, False)
        self.root.configure(bg="#0F172A")

        if ICON_PATH.exists():
            try:
                self.root.iconbitmap(str(ICON_PATH))
            except Exception:
                pass

        self._center_window(430, 235)
        self._build_ui()
        self.root.protocol("WM_DELETE_WINDOW", self.stop_and_exit)

        # Jalankan server di thread terpisah agar jendela langsung responsif
        threading.Thread(target=self._start_or_attach_server, daemon=True).start()

    def _center_window(self, width: int, height: int) -> None:
        screen_w = self.root.winfo_screenwidth()
        screen_h = self.root.winfo_screenheight()
        x = max(0, (screen_w - width) // 2)
        y = max(0, (screen_h - height) // 3)
        self.root.geometry(f"{width}x{height}+{x}+{y}")

    def _build_ui(self) -> None:
        header = tk.Label(
            self.root,
            text="SSCASN Interactive Formation Explorer",
            font=("Segoe UI", 12, "bold"),
            fg="#F8FAFC",
            bg="#0F172A",
        )
        header.pack(pady=(18, 4))

        self.status_var = tk.StringVar(value="Menyiapkan server aplikasi lokal...")
        self.status_label = tk.Label(
            self.root,
            textvariable=self.status_var,
            font=("Segoe UI", 9),
            fg="#93C5FD",
            bg="#0F172A",
        )
        self.status_label.pack(pady=(0, 14))

        btn_frame = tk.Frame(self.root, bg="#0F172A")
        btn_frame.pack(fill="x", padx=28)

        self.open_btn = tk.Button(
            btn_frame,
            text="Buka Website di Browser",
            font=("Segoe UI", 10, "bold"),
            fg="#FFFFFF",
            bg="#2563EB",
            activebackground="#1D4ED8",
            activeforeground="#FFFFFF",
            relief="flat",
            cursor="hand2",
            pady=7,
            state="disabled",
            command=self.open_browser,
        )
        self.open_btn.pack(fill="x", pady=(0, 8))

        bottom_row = tk.Frame(btn_frame, bg="#0F172A")
        bottom_row.pack(fill="x")

        self.shortcut_btn = tk.Button(
            bottom_row,
            text="Pasang Shortcut Desktop",
            font=("Segoe UI", 9),
            fg="#E2E8F0",
            bg="#1E293B",
            activebackground="#334155",
            activeforeground="#FFFFFF",
            relief="flat",
            cursor="hand2",
            pady=6,
            command=self.create_desktop_shortcut,
        )
        self.shortcut_btn.pack(side="left", expand=True, fill="x", padx=(0, 5))

        self.stop_btn = tk.Button(
            bottom_row,
            text="Matikan Server & Keluar",
            font=("Segoe UI", 9, "bold"),
            fg="#FCA5A5",
            bg="#3B1821",
            activebackground="#7F1D1D",
            activeforeground="#FFFFFF",
            relief="flat",
            cursor="hand2",
            pady=6,
            command=self.stop_and_exit,
        )
        self.stop_btn.pack(side="right", expand=True, fill="x", padx=(5, 0))

        footer = tk.Label(
            self.root,
            text="Biarkan jendela kecil ini tetap terbuka selama menggunakan aplikasi.",
            font=("Segoe UI", 8),
            fg="#64748B",
            bg="#0F172A",
        )
        footer.pack(side="bottom", pady=(6, 10))

    def _start_or_attach_server(self) -> None:
        if is_server_healthy(timeout=0.8):
            self.external_server = True
            self.root.after(0, self._on_server_ready)
            webbrowser.open(APP_URL)
            return

        if VENV_STREAMLIT.exists():
            cmd = [
                str(VENV_STREAMLIT),
                "run",
                str(APP_SCRIPT),
                "--server.port",
                str(PORT),
                "--server.headless",
                "true",
                "--browser.gatherUsageStats",
                "false",
            ]
        else:
            cmd = [
                sys.executable,
                "-m",
                "streamlit",
                "run",
                str(APP_SCRIPT),
                "--server.port",
                str(PORT),
                "--server.headless",
                "true",
                "--browser.gatherUsageStats",
                "false",
            ]

        try:
            self.proc = subprocess.Popen(
                cmd,
                cwd=str(PROJECT_DIR),
                stdout=subprocess.DEVNULL,
                stderr=subprocess.DEVNULL,
                creationflags=CREATE_NO_WINDOW,
            )
        except Exception as exc:
            self.root.after(
                0,
                lambda: self.status_var.set(f"Gagal menyalakan server: {exc}"),
            )
            return

        for _ in range(50):
            if self.stopping:
                return
            if is_server_healthy(timeout=0.8):
                self.root.after(0, self._on_server_ready)
                webbrowser.open(APP_URL)
                return
            if self.proc.poll() is not None:
                self.root.after(
                    0,
                    lambda: self.status_var.set("Server berhenti lebih awal. Cek instalasi .venv."),
                )
                return
            time.sleep(0.4)

        self.root.after(0, self._on_server_ready)
        webbrowser.open(APP_URL)

    def _on_server_ready(self) -> None:
        self.status_var.set(f"● Server Aktif — {APP_URL}")
        self.status_label.configure(fg="#34D399")
        self.open_btn.configure(state="normal")

    def open_browser(self) -> None:
        webbrowser.open(APP_URL)

    def create_desktop_shortcut(self) -> None:
        target_exe = str(VENV_PYTHONW if VENV_PYTHONW.exists() else Path(sys.executable))
        launcher_path = str(PROJECT_DIR / "launcher.pyw")
        icon_file = str(ICON_PATH) if ICON_PATH.exists() else target_exe

        ps_script = (
            "$desk = [Environment]::GetFolderPath('Desktop'); "
            "$lnk = Join-Path $desk 'SSCASN Explorer.lnk'; "
            "$ws = New-Object -ComObject WScript.Shell; "
            "$s = $ws.CreateShortcut($lnk); "
            f"$s.TargetPath = '{target_exe}'; "
            f"$s.Arguments = '\"{launcher_path}\"'; "
            f"$s.WorkingDirectory = '{PROJECT_DIR}'; "
            f"$s.IconLocation = '{icon_file}'; "
            "$s.Description = 'Buka SSCASN Interactive Formation Explorer'; "
            "$s.Save(); "
            "Write-Output $lnk"
        )
        try:
            res = subprocess.run(
                ["powershell", "-NoProfile", "-Command", ps_script],
                check=True,
                capture_output=True,
                text=True,
                creationflags=CREATE_NO_WINDOW,
            )
            created_path = res.stdout.strip()
            messagebox.showinfo(
                "Shortcut Berhasil Dibuat",
                f"Shortcut aplikasi 'SSCASN Explorer' telah ditambahkan di Desktop Anda!\n\nLokasi: {created_path}",
            )
        except Exception as exc:
            messagebox.showerror("Gagal Membuat Shortcut", f"Detail kesalahan: {exc}")

    def stop_and_exit(self) -> None:
        self.stopping = True
        if self.proc is not None and self.proc.poll() is None:
            try:
                subprocess.run(
                    ["taskkill", "/PID", str(self.proc.pid), "/T", "/F"],
                    stdout=subprocess.DEVNULL,
                    stderr=subprocess.DEVNULL,
                    creationflags=CREATE_NO_WINDOW,
                )
            except Exception:
                self.proc.terminate()
        self.root.destroy()


if __name__ == "__main__":
    root_win = tk.Tk()
    app = SSCASNLauncherApp(root_win)
    root_win.mainloop()
