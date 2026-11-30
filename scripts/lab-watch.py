#!/usr/bin/env python3
"""
Persistent, scalable live KVM virtual machine preview window (Picture-in-Picture).
- Streams frames directly in RAM via libvirt (~20 ms / frame, zero disk writes).
- Survives guest reboots, shutdowns, and snapshot reverts without disconnecting.
- Scales smoothly to any size while preserving aspect ratio.
- Does not grab mouse cursor or keyboard focus while working in an IDE.
"""
import io
import json
import os
from pathlib import Path
import signal
import subprocess
import sys
import threading
import tkinter as tk
from tkinter import ttk
import libvirt
from PIL import Image, ImageDraw, ImageTk

PROJECT_ROOT = Path(__file__).resolve().parent.parent


def _load_default_vms() -> list[str]:
    env_vm = os.environ.get("SP_LAB_VM", "").strip()
    cfg_path_raw = os.environ.get("SP_LAB_CONFIG", "").strip()
    cfg_path = Path(cfg_path_raw) if cfg_path_raw else (PROJECT_ROOT / "lab.local.json")
    vms: list[str] = []
    if env_vm:
        vms.append(env_vm)
    if cfg_path.is_file():
        try:
            data = json.loads(cfg_path.read_text(encoding="utf-8"))
            for item in data.get("watch_default_vms", []) or []:
                name = str(item).strip()
                if name and name not in vms:
                    vms.append(name)
            vm_map = data.get("vms") or {}
            for role in ("sp", "dc", "sql"):
                entry = vm_map.get(role) or {}
                name = str(entry.get("name", "")).strip()
                if name and name not in vms:
                    vms.append(name)
        except Exception:
            pass
    return vms


DEFAULT_VMS = _load_default_vms()


def _is_connection_level_libvirt_error(exc: Exception) -> bool:
    if not isinstance(exc, libvirt.libvirtError):
        return False
    try:
        code = exc.get_error_code()
        domain = exc.get_error_domain()
    except Exception:
        return True
    transient_domain_codes = {
        getattr(libvirt, "VIR_ERR_NO_DOMAIN", -1),
        getattr(libvirt, "VIR_ERR_OPERATION_INVALID", -1),
        getattr(libvirt, "VIR_ERR_OPERATION_FAILED", -1),
        getattr(libvirt, "VIR_ERR_OPERATION_TIMEOUT", -1),
    }
    if code in transient_domain_codes:
        return False
    conn_domains = {
        getattr(libvirt, "VIR_FROM_RPC", -1),
        getattr(libvirt, "VIR_FROM_REMOTE", -1),
    }
    conn_codes = {
        getattr(libvirt, "VIR_ERR_RPC", -1),
        getattr(libvirt, "VIR_ERR_SYSTEM_ERROR", -1),
        getattr(libvirt, "VIR_ERR_INTERNAL_ERROR", -1),
        getattr(libvirt, "VIR_ERR_NO_CONNECT", -1),
    }
    return (domain in conn_domains) or (code in conn_codes)


def discover_vms(conn=None, extra_vm: str = "") -> list[str]:
    close_after = False
    if conn is None:
        try:
            conn = libvirt.open("qemu:///system")
            close_after = True
        except Exception:
            conn = None
    running = []
    inactive = []
    if conn is not None:
        try:
            for dom in conn.listAllDomains(0):
                name = dom.name()
                st, _ = dom.state()
                if st == libvirt.VIR_DOMAIN_RUNNING:
                    running.append(name)
                else:
                    inactive.append(name)
        except Exception:
            pass
        finally:
            if close_after:
                try:
                    conn.close()
                except Exception:
                    pass
    running.sort()
    inactive.sort()
    ordered = []
    for candidate in ([extra_vm] if extra_vm else []) + running + DEFAULT_VMS + inactive:
        if candidate and candidate not in ordered:
            ordered.append(candidate)
    return ordered or list(DEFAULT_VMS)


class KvmLiveWatcher:
    def __init__(self, root: tk.Tk, initial_vm: str = "", fps: int = 5):
        self.root = root
        self.vm_name = tk.StringVar(value=initial_vm)
        self.fps_var = tk.IntVar(value=max(1, min(12, int(fps))))
        self.topmost_var = tk.BooleanVar(value=True)
        self.status_var = tk.StringVar(value="Connecting...")

        self.conn = None
        self._conn_lock = threading.Lock()
        self._fetch_in_progress = False
        self.console_proc = None
        self._after_id = None
        self._closed = False
        self.last_pil_image = None
        self.tk_image = None

        self.root.title(f"KVM Live Preview: {initial_vm or '(select VM)'}")
        self.root.geometry("720x480")
        self.root.minsize(280, 190)
        self.root.configure(bg="#1e1e1e")
        self.root.attributes("-topmost", True)
        self.root.protocol("WM_DELETE_WINDOW", self.close)

        self._build_ui()
        self.vm_name.trace_add("write", self._on_vm_change)
        self._schedule_next_frame(10)

    def _build_ui(self):
        bar = tk.Frame(self.root, bg="#2b2b2b", height=30, padx=6, pady=3)
        bar.pack(side=tk.TOP, fill=tk.X)

        tk.Label(bar, text="VM:", bg="#2b2b2b", fg="#dcdcdc", font=("Sans", 9)).pack(side=tk.LEFT)
        with self._conn_lock:
            initial_vms = discover_vms(self._ensure_conn_locked(), extra_vm=self.vm_name.get())
        if not self.vm_name.get() and initial_vms:
            self.vm_name.set(initial_vms[0])
            self.root.title(f"KVM Live Preview: {initial_vms[0]}")
        self.vm_combo = ttk.Combobox(
            bar,
            textvariable=self.vm_name,
            values=initial_vms,
            postcommand=self._refresh_vm_list,
            state="readonly",
            width=22,
            font=("Sans", 9),
        )
        self.vm_combo.pack(side=tk.LEFT, padx=(4, 10))

        tk.Label(bar, text="FPS:", bg="#2b2b2b", fg="#dcdcdc", font=("Sans", 9)).pack(side=tk.LEFT)
        fps_spin = tk.Spinbox(
            bar,
            from_=1,
            to=10,
            textvariable=self.fps_var,
            width=3,
            bg="#3c3f41",
            fg="#ffffff",
            buttonbackground="#3c3f41",
            relief=tk.FLAT,
            font=("Sans", 9),
        )
        fps_spin.pack(side=tk.LEFT, padx=(4, 10))

        top_chk = tk.Checkbutton(
            bar,
            text="Always on top",
            variable=self.topmost_var,
            command=self._toggle_topmost,
            bg="#2b2b2b",
            fg="#dcdcdc",
            selectcolor="#3c3f41",
            activebackground="#2b2b2b",
            activeforeground="#ffffff",
            highlightthickness=0,
            font=("Sans", 9),
        )
        top_chk.pack(side=tk.LEFT, padx=(0, 10))

        self.btn_console = tk.Button(
            bar,
            text="Interactive Console",
            command=self._toggle_interactive_console,
            bg="#365880",
            fg="#ffffff",
            activebackground="#4a76a8",
            activeforeground="#ffffff",
            relief=tk.FLAT,
            padx=6,
            pady=1,
            font=("Sans", 8, "bold"),
        )
        self.btn_console.pack(side=tk.RIGHT, padx=(6, 0))

        self.status_lbl = tk.Label(
            bar,
            textvariable=self.status_var,
            bg="#2b2b2b",
            fg="#76d275",
            font=("Monospace", 8, "bold"),
        )
        self.status_lbl.pack(side=tk.RIGHT, padx=6)

        self.canvas = tk.Canvas(self.root, bg="#121212", highlightthickness=0)
        self.canvas.pack(side=tk.TOP, fill=tk.BOTH, expand=True)
        self.canvas.bind("<Configure>", lambda _e: self._redraw_canvas())

    def _refresh_vm_list(self):
        with self._conn_lock:
            self.vm_combo["values"] = discover_vms(self._ensure_conn_locked(), extra_vm=self.vm_name.get())

    def _toggle_topmost(self):
        self.root.attributes("-topmost", bool(self.topmost_var.get()))

    def _on_vm_change(self, *_args):
        vm = self.vm_name.get()
        self.root.title(f"KVM Live Preview: {vm}")
        self.last_pil_image = None
        self._redraw_canvas()

    def _stop_console_proc(self):
        if self.console_proc is not None and self.console_proc.poll() is None:
            self.console_proc.terminate()
            try:
                self.console_proc.wait(timeout=1)
            except Exception:
                self.console_proc.kill()
                try:
                    self.console_proc.wait(timeout=2)
                except Exception:
                    pass
        self.console_proc = None

    def _toggle_interactive_console(self):
        if self.console_proc is not None and self.console_proc.poll() is None:
            self._stop_console_proc()
            self.btn_console.configure(text="Interactive Console", bg="#365880")
            return

        vm = self.vm_name.get().strip()
        if not vm:
            self.status_var.set("No VM selected")
            return
        try:
            self.console_proc = subprocess.Popen(
                ["virt-viewer", "--connect", "qemu:///system", "--", vm],
                stdout=subprocess.DEVNULL,
                stderr=subprocess.DEVNULL,
            )
            self.btn_console.configure(text="Close Console", bg="#a84332")
        except FileNotFoundError:
            self.console_proc = None
            self.status_var.set("virt-viewer not installed")
            self.status_lbl.configure(fg="#ff8a65")
        except OSError as exc:
            self.console_proc = None
            self.status_var.set(f"Console error: {exc}")
            self.status_lbl.configure(fg="#ff8a65")

    def _close_conn_locked(self):
        if self.conn is not None:
            try:
                self.conn.close()
            except Exception:
                pass
            self.conn = None

    def close(self):
        if self._closed:
            return
        self._closed = True
        if self._after_id is not None:
            try:
                self.root.after_cancel(self._after_id)
            except Exception:
                pass
            self._after_id = None
        self._stop_console_proc()
        with self._conn_lock:
            self._close_conn_locked()
        try:
            self.root.destroy()
        except Exception:
            pass

    def _ensure_conn_locked(self):
        if self.conn is not None:
            try:
                if self.conn.isAlive():
                    return self.conn
            except Exception:
                pass
            self._close_conn_locked()
        try:
            self.conn = libvirt.open("qemu:///system")
        except Exception:
            self.conn = None
        return self.conn

    def _fetch_frame_worker(self, vm: str):
        im = None
        status = "No VM selected"
        if vm:
            im, status = self._fetch_frame(vm)
        if not self._closed:
            try:
                self.root.after(0, self._on_frame_ready, im, status, vm)
            except Exception:
                self._fetch_in_progress = False
        else:
            self._fetch_in_progress = False

    def _fetch_frame(self, vm: str):
        with self._conn_lock:
            if self._closed:
                return None, "Closing..."
            conn = self._ensure_conn_locked()
            if conn is None:
                return None, "No libvirt connection"

            st = None
            try:
                dom = conn.lookupByName(vm)
                state, _ = dom.state()
                if state != libvirt.VIR_DOMAIN_RUNNING:
                    state_names = {
                        libvirt.VIR_DOMAIN_SHUTOFF: "SHUT OFF",
                        libvirt.VIR_DOMAIN_PAUSED: "PAUSED",
                        libvirt.VIR_DOMAIN_SHUTDOWN: "SHUTTING DOWN...",
                        libvirt.VIR_DOMAIN_PMSUSPENDED: "SUSPENDED",
                    }
                    return None, f"{state_names.get(state, 'UNAVAILABLE')} (waiting...)"

                st = conn.newStream(0)
                dom.screenshot(st, 0, 0)
                chunks = []
                st.recvAll(lambda _s, buf, op: op.append(buf), chunks)
                st.finish()
                st = None
                raw = b"".join(chunks)
                im = Image.open(io.BytesIO(raw))
                im.load()
                return im, f"ONLINE {im.size[0]}x{im.size[1]}"
            except libvirt.libvirtError as exc:
                if st is not None:
                    try:
                        st.abort()
                    except Exception:
                        pass
                if exc.get_error_code() == getattr(libvirt, "VIR_ERR_NO_DOMAIN", -1):
                    return None, "VM NOT FOUND"
                if _is_connection_level_libvirt_error(exc) or not conn.isAlive():
                    self._close_conn_locked()
                return None, "REBOOTING / SNAPSHOT..."
            except Exception:
                if st is not None:
                    try:
                        st.abort()
                    except Exception:
                        pass
                try:
                    if not conn.isAlive():
                        self._close_conn_locked()
                except Exception:
                    self._close_conn_locked()
                return None, "REBOOTING / SNAPSHOT..."

    def _redraw_canvas(self):
        cw = self.canvas.winfo_width()
        ch = self.canvas.winfo_height()
        if cw < 20 or ch < 20:
            return

        if self.last_pil_image is None:
            self.canvas.delete("all")
            self.canvas.create_text(
                cw // 2,
                ch // 2,
                text=f"{self.vm_name.get()}: {self.status_var.get()}",
                fill="#aaaaaa",
                font=("Sans", 11, "bold"),
            )
            return

        iw, ih = self.last_pil_image.size
        scale = min(cw / iw, ch / ih)
        nw = max(1, int(iw * scale))
        nh = max(1, int(ih * scale))

        resampling = getattr(Image, "Resampling", Image)
        resized = self.last_pil_image.resize((nw, nh), resampling.BILINEAR)
        self.tk_image = ImageTk.PhotoImage(resized)
        self.canvas.delete("all")
        self.canvas.create_image(cw // 2, ch // 2, anchor=tk.CENTER, image=self.tk_image)

    def _on_frame_ready(self, im, status: str, requested_vm: str):
        self._fetch_in_progress = False
        if self._closed:
            return
        if requested_vm == self.vm_name.get():
            self.status_var.set(status)
            if im is not None:
                self.status_lbl.configure(fg="#76d275")
                self.last_pil_image = im
            else:
                self.status_lbl.configure(fg="#ffb74d")
                if self.last_pil_image is not None:
                    overlay = self.last_pil_image.copy()
                    draw = ImageDraw.Draw(overlay)
                    w, h = overlay.size
                    draw.rectangle((0, h - 50, w, h), fill=(20, 20, 20))
                    self.last_pil_image = overlay
            self._redraw_canvas()

        try:
            fps = max(1, min(12, int(self.fps_var.get())))
        except Exception:
            fps = 5
        self._schedule_next_frame(int(1000 / fps))

    def _tick(self):
        if self._closed:
            return
        if self.console_proc is not None and self.console_proc.poll() is not None:
            self.console_proc = None
            self.btn_console.configure(text="Interactive Console", bg="#365880")
        if self._fetch_in_progress:
            self._schedule_next_frame(100)
            return
        self._fetch_in_progress = True
        vm = self.vm_name.get().strip()
        threading.Thread(target=self._fetch_frame_worker, args=(vm,), daemon=True).start()

    def _schedule_next_frame(self, delay_ms: int):
        if not self._closed:
            self._after_id = self.root.after(delay_ms, self._tick)


def main():
    # Suppress default libvirt stderr error messages during transient VM reboots
    libvirt.registerErrorHandler(lambda _ctx, _err: None, None)
    if len(sys.argv) > 1 and sys.argv[1].strip():
        vm = sys.argv[1].strip()
    else:
        available = discover_vms()
        vm = available[0] if available else ""
    fps = 5
    if len(sys.argv) > 2:
        try:
            fps = max(1, min(12, int(sys.argv[2])))
        except ValueError:
            print(f"Warning: invalid FPS value {sys.argv[2]!r}, defaulting to 5.", file=sys.stderr)
            fps = 5
    root = tk.Tk()
    watcher = KvmLiveWatcher(root, initial_vm=vm, fps=fps)

    def _handle_signal(_signum, _frame):
        try:
            root.after(0, watcher.close)
        except Exception:
            watcher.close()

    for sig in (signal.SIGINT, signal.SIGTERM):
        try:
            signal.signal(sig, _handle_signal)
        except Exception:
            pass

    try:
        root.mainloop()
    finally:
        watcher.close()


if __name__ == "__main__":
    main()
