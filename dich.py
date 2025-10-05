"""
EN→VI Translator (googletrans) — Enhanced Desktop App
=====================================================
• Modernized Tkinter/ttk UI (resizable split panes, status bar, context menus)
• Background translation with chunking, retries, cancel, progress, elapsed time
• Language controls: auto/en → vi by default, one-click Swap
• File I/O: open .txt/.docx, save .txt, export .docx (if python-docx installed)
• History: searchable list, preview tooltip, re-load entry, delete one/all
• Preferences: tune chunk/retries/backoff; persist window size & last session
• Selection-only translate; copy result; word/char counters; diagnostics dialog
• CLI mode: python en2vi_gui_plus.py "Your text here"

Requires
--------
Python 3.8+
pip install "googletrans==4.0.0-rc1" python-docx

Note: googletrans uses unofficial endpoints; it can fail if upstream changes.
This app adds retries/backoff and graceful errors but cannot guarantee uptime.
"""
from __future__ import annotations

import json
import os
import queue
import sys
import threading
import time
from dataclasses import dataclass
from pathlib import Path
from typing import List, Optional, Tuple

import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from tkinter.scrolledtext import ScrolledText

# Optional: docx support for file import/export
try:
    from docx import Document  # type: ignore
    from docx.shared import Pt  # type: ignore
except Exception:
    Document = None  # graceful if python-docx is missing

# --- googletrans -------------------------------------------------------------
try:
    from googletrans import Translator
except Exception as e:  # pragma: no cover
    raise SystemExit(
        'googletrans is not installed. Run: pip install "googletrans==4.0.0-rc1"\n'
        f"Original import error: {e}"
    )

APP_NAME = "EN→VI Translator (enhanced)"
SETTINGS_PATH = Path.home() / ".en2vi_settings.json"
LOG_PATH = Path.home() / "en2vi_errors.log"

# ------------------------------ Utilities -----------------------------------

def log_error(msg: str) -> None:
    try:
        with LOG_PATH.open("a", encoding="utf-8") as f:
            f.write(time.strftime("[%Y-%m-%d %H:%M:%S] ") + msg + "\n")
    except Exception:
        pass


def save_settings(data: dict) -> None:
    try:
        SETTINGS_PATH.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
    except Exception as e:
        log_error(f"save_settings failed: {e}")


def load_settings() -> dict:
    try:
        if SETTINGS_PATH.exists():
            return json.loads(SETTINGS_PATH.read_text(encoding="utf-8"))
    except Exception as e:
        log_error(f"load_settings failed: {e}")
    return {}


def chunks(text: str, max_len: int) -> List[str]:
    """Split text into near-sentence chunks under max_len chars avoiding hard cuts."""
    text = text.strip()
    if not text:
        return []
    if len(text) <= max_len:
        return [text]
    parts: List[str] = []
    start = 0
    while start < len(text):
        end = min(len(text), start + max_len)
        window = text[start:end]
        # break at last punctuation/newline if possible
        cut = max(window.rfind("\n"), window.rfind("."), window.rfind("!"), window.rfind("?"))
        if cut == -1 or end == len(text):
            cut = len(window)
        parts.append(window[:cut].strip())
        start += cut
    # merge tiny trailing pieces
    merged: List[str] = []
    for p in parts:
        if not p:
            continue
        if merged and len(merged[-1]) + len(p) < int(max_len * 0.6):
            merged[-1] = (merged[-1] + " " + p).strip()
        else:
            merged.append(p)
    return merged


# ---------------------------- Core service ----------------------------------
@dataclass
class TranslateConfig:
    src: str = "auto"  # 'en' to fix English
    dest: str = "vi"
    max_chunk: int = 4500
    retries: int = 3
    backoff: float = 1.2


class En2ViService:
    def __init__(self, cfg: Optional[TranslateConfig] = None):
        self.cfg = cfg or TranslateConfig()
        self._translator = Translator()

    def translate_text(self, text: str) -> str:
        text = (text or "").strip()
        if not text:
            return ""
        pieces = chunks(text, self.cfg.max_chunk)
        out_parts: List[str] = []
        for piece in pieces:
            out_parts.append(self._translate_once_with_retry(piece))
        return "\n".join(out_parts).strip()

    def _translate_once_with_retry(self, text: str) -> str:
        exc: Optional[Exception] = None
        for attempt in range(1, self.cfg.retries + 1):
            try:
                res = self._translator.translate(text, src=self.cfg.src, dest=self.cfg.dest)
                return res.text
            except Exception as e:
                exc = e
                time.sleep(self.cfg.backoff ** attempt)
        raise RuntimeError(f"Translation failed after {self.cfg.retries} retries: {exc}")


# ------------------------------ UI Helpers ----------------------------------
class ToolTip:
    def __init__(self, widget: tk.Widget, text: str, delay: int = 700):
        self.widget = widget
        self.text = text
        self.delay = delay
        self.tw: Optional[tk.Toplevel] = None
        self.after_id: Optional[str] = None
        widget.bind("<Enter>", self._schedule)
        widget.bind("<Leave>", self._hide)

    def _schedule(self, _):
        self.after_id = self.widget.after(self.delay, self._show)

    def _show(self):
        if self.tw is not None:
            return
        x, y, _, _ = self.widget.bbox("insert") or (0, 0, 0, 0)
        x += self.widget.winfo_rootx() + 20
        y += self.widget.winfo_rooty() + 20
        self.tw = tk.Toplevel(self.widget)
        self.tw.wm_overrideredirect(True)
        self.tw.wm_geometry(f"+{x}+{y}")
        label = tk.Label(self.tw, text=self.text, justify=tk.LEFT,
                         background="#ffffe0", relief=tk.SOLID, borderwidth=1,
                         font=("Segoe UI", 9))
        label.pack(ipadx=6, ipady=3)

    def _hide(self, _):
        if self.after_id:
            self.widget.after_cancel(self.after_id)
            self.after_id = None
        if self.tw is not None:
            self.tw.destroy()
            self.tw = None


# ------------------------------ Main App ------------------------------------
class TranslatorApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(APP_NAME)
        self.geometry("1100x720")
        self.minsize(900, 560)
        self._settings = load_settings()

        self.service = En2ViService(TranslateConfig(
            src=self._settings.get("src", "auto"),
            dest=self._settings.get("dest", "vi"),
            max_chunk=int(self._settings.get("max_chunk", 4500)),
            retries=int(self._settings.get("retries", 3)),
            backoff=float(self._settings.get("backoff", 1.2)),
        ))
        self._worker: Optional[threading.Thread] = None
        self._cancel = threading.Event()
        self._queue: "queue.Queue[Tuple[str, Optional[str]]]" = queue.Queue()
        self._t0 = 0.0

        self._build_menu()
        self._build_ui()
        self._bind_shortcuts()
        self._load_last_session()
        self.after(80, self._poll_queue)

    # ---------- Menus ----------
    def _build_menu(self) -> None:
        menubar = tk.Menu(self)

        # File
        m_file = tk.Menu(menubar, tearoff=False)
        m_file.add_command(label="Open .txt/.docx…", command=self.on_open_file, accelerator="Ctrl+O")
        m_file.add_command(label="Save output as .txt…", command=self.on_save_output, accelerator="Ctrl+S")
        m_file.add_command(label="Export output as .docx…", command=self.on_export_docx)
        m_file.add_separator()
        m_file.add_command(label="Exit", command=self.on_exit)
        menubar.add_cascade(label="File", menu=m_file)

        # Edit
        m_edit = tk.Menu(menubar, tearoff=False)
        m_edit.add_command(label="Undo", command=lambda: self._try_event(self.txt_in.edit_undo), accelerator="Ctrl+Z")
        m_edit.add_command(label="Redo", command=lambda: self._try_event(self.txt_in.edit_redo), accelerator="Ctrl+Y")
        m_edit.add_separator()
        m_edit.add_command(label="Select All (Input)", command=lambda: self._select_all(self.txt_in), accelerator="Ctrl+A")
        m_edit.add_command(label="Select All (Output)", command=lambda: self._select_all(self.txt_out))
        menubar.add_cascade(label="Edit", menu=m_edit)

        # Settings
        m_cfg = tk.Menu(menubar, tearoff=False)
        self._src_var = tk.StringVar(value=self.service.cfg.src)
        self._dest_var = tk.StringVar(value=self.service.cfg.dest)
        m_cfg.add_radiobutton(label="Source: auto-detect", variable=self._src_var, value="auto", command=self.on_change_lang)
        m_cfg.add_radiobutton(label="Source: English (en)", variable=self._src_var, value="en", command=self.on_change_lang)
        m_cfg.add_separator()
        m_cfg.add_radiobutton(label="Target: Vietnamese (vi)", variable=self._dest_var, value="vi", command=self.on_change_lang)
        m_cfg.add_separator()
        m_cfg.add_command(label="Advanced…", command=self.on_advanced)
        menubar.add_cascade(label="Settings", menu=m_cfg)

        # Help
        m_help = tk.Menu(menubar, tearoff=False)
        m_help.add_command(label="Diagnostics", command=self.on_diag)
        m_help.add_command(label="About", command=self.on_about)
        menubar.add_cascade(label="Help", menu=m_help)

        self.config(menu=menubar)

    # ---------- UI ----------
    def _build_ui(self) -> None:
        # Top toolbar
        top = ttk.Frame(self, padding=(10, 8))
        top.pack(fill=tk.X)

        self.btn_translate = ttk.Button(top, text="Translate (Ctrl+Enter)", command=self.on_translate)
        self.btn_translate.pack(side=tk.LEFT)

        self.btn_cancel = ttk.Button(top, text="Cancel", command=self.on_cancel, state=tk.DISABLED)
        self.btn_cancel.pack(side=tk.LEFT, padx=(8, 0))

        ttk.Separator(top, orient=tk.VERTICAL).pack(side=tk.LEFT, fill=tk.Y, padx=10)

        ttk.Label(top, text="Source:").pack(side=tk.LEFT)
        self.cmb_src = ttk.Combobox(top, width=7, state="readonly",
                                    values=["auto", "en"], textvariable=self._src_var)
        self.cmb_src.pack(side=tk.LEFT, padx=(4, 10))

        ttk.Label(top, text="Target:").pack(side=tk.LEFT)
        self.cmb_dst = ttk.Combobox(top, width=7, state="readonly",
                                    values=["vi"], textvariable=self._dest_var)
        self.cmb_dst.pack(side=tk.LEFT, padx=(4, 10))

        self.btn_swap = ttk.Button(top, text="Swap", command=self.on_swap)
        self.btn_swap.pack(side=tk.LEFT)
        ToolTip(self.btn_swap, "Swap source/target languages")

        ttk.Separator(top, orient=tk.VERTICAL).pack(side=tk.LEFT, fill=tk.Y, padx=10)
        self.lbl_count = ttk.Label(top, text="Chars: 0 | Words: 0")
        self.lbl_count.pack(side=tk.LEFT)

        # Paned window for side-by-side editors
        paned = ttk.PanedWindow(self, orient=tk.HORIZONTAL)
        paned.pack(fill=tk.BOTH, expand=True, padx=10, pady=(0, 10))

        left = ttk.Frame(paned)
        right = ttk.Frame(paned)
        paned.add(left, weight=1)
        paned.add(right, weight=1)

        ttk.Label(left, text="Source Text").pack(anchor="w")
        self.txt_in = ScrolledText(left, wrap=tk.WORD, undo=True)
        self.txt_in.pack(fill=tk.BOTH, expand=True)
        self.txt_in.bind("<<Modified>>", self._on_text_change)
        self._attach_context_menu(self.txt_in)

        left_actions = ttk.Frame(left)
        left_actions.pack(fill=tk.X, pady=(6, 0))
        ttk.Button(left_actions, text="Paste", command=self.on_paste).pack(side=tk.LEFT)
        ttk.Button(left_actions, text="Clear", command=self.on_clear_input).pack(side=tk.LEFT, padx=6)
        ttk.Button(left_actions, text="Translate Selection", command=self.on_translate_selection).pack(side=tk.LEFT, padx=6)

        ttk.Label(right, text="Result (Vietnamese)").pack(anchor="w")
        self.txt_out = ScrolledText(right, wrap=tk.WORD, undo=True)
        self.txt_out.pack(fill=tk.BOTH, expand=True)
        self._attach_context_menu(self.txt_out)

        right_actions = ttk.Frame(right)
        right_actions.pack(fill=tk.X, pady=(6, 0))
        ttk.Button(right_actions, text="Copy result", command=lambda: self._copy(self.txt_out)).pack(side=tk.LEFT)
        ttk.Button(right_actions, text="Clear", command=self.on_clear_output).pack(side=tk.LEFT, padx=6)

        # History panel
        hist_frame = ttk.LabelFrame(self, text="History (double-click to load)")
        hist_frame.pack(fill=tk.BOTH, padx=10, pady=(0, 8))

        top_hist = ttk.Frame(hist_frame)
        top_hist.pack(fill=tk.X, padx=6, pady=6)
        ttk.Label(top_hist, text="Search:").pack(side=tk.LEFT)
        self.hist_query = tk.StringVar()
        ent = ttk.Entry(top_hist, textvariable=self.hist_query)
        ent.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=6)
        ttk.Button(top_hist, text="Filter", command=self._filter_history).pack(side=tk.LEFT)
        ttk.Button(top_hist, text="Clear filter", command=self._refresh_history_list).pack(side=tk.LEFT, padx=(6, 0))
        ttk.Button(top_hist, text="Delete selected", command=self._delete_selected_history).pack(side=tk.LEFT, padx=(12, 0))
        ttk.Button(top_hist, text="Delete all", command=self._delete_all_history).pack(side=tk.LEFT, padx=(6, 0))

        self.history = tk.Listbox(hist_frame, height=5)
        self.history.pack(fill=tk.BOTH, expand=True, padx=6, pady=(0, 8))
        self.history.bind("<Double-Button-1>", self.on_history_open)
        self.history.bind("<Motion>", self._on_hist_motion)
        self._hist_tooltip: Optional[ToolTip] = None

        # Status bar
        bottom = ttk.Frame(self, padding=(10, 0, 10, 10))
        bottom.pack(fill=tk.X)
        self.status = tk.StringVar(value="Ready.")
        ttk.Label(bottom, textvariable=self.status, anchor="w").pack(side=tk.LEFT, fill=tk.X, expand=True)
        self.pbar = ttk.Progressbar(bottom, mode="determinate", value=0, maximum=100, length=260)
        self.pbar.pack(side=tk.RIGHT)

    # ---------- Context menu ----------
    def _attach_context_menu(self, text_widget: ScrolledText) -> None:
        menu = tk.Menu(text_widget, tearoff=False)
        menu.add_command(label="Cut", command=lambda: text_widget.event_generate("<<Cut>>"))
        menu.add_command(label="Copy", command=lambda: text_widget.event_generate("<<Copy>>"))
        menu.add_command(label="Paste", command=lambda: text_widget.event_generate("<<Paste>>"))
        menu.add_separator()
        menu.add_command(label="Select All", command=lambda: self._select_all(text_widget))

        def show_menu(event):
            menu.tk_popup(event.x_root, event.y_root)
        text_widget.bind("<Button-3>", show_menu)

    # ---------- Shortcuts ----------
    def _bind_shortcuts(self) -> None:
        self.bind("<Control-Return>", lambda e: self.on_translate())
        self.bind("<Control-Enter>", lambda e: self.on_translate())
        self.bind("<Control-l>", lambda e: self.on_clear_output())
        self.bind("<Control-s>", lambda e: self.on_save_output())
        self.bind("<Control-o>", lambda e: self.on_open_file())
        self.bind("<Control-a>", lambda e: self._select_all(self.txt_in))
        self.bind("<Escape>", lambda e: self.on_cancel())

    # ---------- Small helpers ----------
    def _copy(self, widget: tk.Text) -> None:
        try:
            text = widget.get("1.0", tk.END).strip()
            if not text:
                messagebox.showinfo(APP_NAME, "Nothing to copy.")
                return
            self.clipboard_clear()
            self.clipboard_append(text)
            self.status.set("Copied to clipboard.")
        except Exception as e:
            log_error(f"copy failed: {e}")
            messagebox.showerror(APP_NAME, f"Copy failed: {e}")

    def _select_all(self, widget: tk.Text) -> None:
        widget.tag_add("sel", "1.0", "end-1c")
        widget.mark_set("insert", "1.0")
        widget.see("insert")
        return "break"

    def _try_event(self, fn):
        try:
            fn()
        except Exception:
            pass

    # ---------- Event handlers ----------
    def _on_text_change(self, *_):
        try:
            self.txt_in.edit_modified(False)
            txt = self.txt_in.get("1.0", tk.END).strip()
            chars = len(txt)
            words = len([w for w in txt.split() if w])
            self.lbl_count.config(text=f"Chars: {chars} | Words: {words}")
            self._save_session(txt, self.txt_out.get("1.0", tk.END))
        except Exception:
            pass

    def on_swap(self):
        # For simplicity we only toggle en<->vi with auto detection
        src = self._src_var.get()
        dest = self._dest_var.get()
        if dest != "vi":
            dest = "vi"
        self._src_var.set("en" if src != "en" else "auto")
        self._dest_var.set(dest)
        self.on_change_lang()

    def on_translate_selection(self):
        sel = self.txt_in.get("sel.first", "sel.last") if self.txt_in.tag_ranges("sel") else ""
        if not sel.strip():
            messagebox.showinfo(APP_NAME, "No selection in the input. Select some text first.")
            return
        self._do_translate(sel, replace_output=True)

    def on_translate(self):
        text = self.txt_in.get("1.0", tk.END).strip()
        if not text:
            messagebox.showinfo(APP_NAME, "Please enter some text to translate.")
            return
        self._do_translate(text, replace_output=True)

    def _do_translate(self, text: str, replace_output: bool) -> None:
        if self._worker and self._worker.is_alive():
            messagebox.showwarning(APP_NAME, "Translation already running. Please wait or Cancel.")
            return
        # Prepare
        self._cancel.clear()
        self.status.set("Translating…")
        self.btn_translate.config(state=tk.DISABLED)
        self.btn_cancel.config(state=tk.NORMAL)
        self.pbar.config(value=0)
        if replace_output:
            self.txt_out.delete("1.0", tk.END)

        pieces = chunks(text, self.service.cfg.max_chunk)
        total = max(1, len(pieces))
        self._t0 = time.time()

        def worker():
            try:
                out_parts: List[str] = []
                for i, piece in enumerate(pieces, 1):
                    if self._cancel.is_set():
                        self._queue.put(("status", "Cancelled."))
                        return
                    try:
                        res = self.service._translate_once_with_retry(piece)
                    except Exception as e:
                        log_error(f"piece {i}/{total} failed: {e}")
                        self._queue.put(("error", f"Chunk {i}/{total} failed: {e}"))
                        return
                    out_parts.append(res)
                    self._queue.put(("progress", f"{int(i/total*100)}"))
                result = "\n".join(out_parts)
                self._queue.put(("result", result))
                # update history (source→target pair)
                self._append_history_item(text, result)
            except Exception as e:
                log_error(f"worker top-level: {e}")
                self._queue.put(("error", str(e)))

        self._worker = threading.Thread(target=worker, daemon=True)
        self._worker.start()

    def on_cancel(self):
        if self._worker and self._worker.is_alive():
            self._cancel.set()
            self.status.set("Cancelling…")

    def on_paste(self):
        try:
            s = self.clipboard_get()
        except Exception:
            s = ""
        if s:
            self.txt_in.delete("1.0", tk.END)
            self.txt_in.insert(tk.END, s)

    def on_clear_input(self):
        self.txt_in.delete("1.0", tk.END)

    def on_clear_output(self):
        self.txt_out.delete("1.0", tk.END)

    def on_open_file(self):
        path = filedialog.askopenfilename(
            title="Open text or docx",
            filetypes=[
                ("Text files", "*.txt"),
                ("Word documents", "*.docx"),
                ("All files", "*.*"),
            ],
        )
        if not path:
            return
        try:
            if path.lower().endswith(".docx"):
                if Document is None:
                    messagebox.showerror(APP_NAME, "python-docx not installed. Run: pip install python-docx")
                    return
                doc = Document(path)
                text = "\n".join(p.text for p in doc.paragraphs)
            else:
                text = Path(path).read_text(encoding="utf-8", errors="ignore")
            self.txt_in.delete("1.0", tk.END)
            self.txt_in.insert(tk.END, text)
            self.status.set(f"Loaded: {os.path.basename(path)}")
        except Exception as e:
            log_error(f"open_file: {e}")
            messagebox.showerror(APP_NAME, f"Failed to open file: {e}")

    def on_save_output(self):
        text = self.txt_out.get("1.0", tk.END).strip()
        if not text:
            messagebox.showinfo(APP_NAME, "There is no translated text to save.")
            return
        path = filedialog.asksaveasfilename(
            title="Save output as",
            defaultextension=".txt",
            filetypes=[("Text files", "*.txt")],
        )
        if not path:
            return
        try:
            Path(path).write_text(text, encoding="utf-8")
            self.status.set(f"Saved: {os.path.basename(path)}")
        except Exception as e:
            log_error(f"save_output: {e}")
            messagebox.showerror(APP_NAME, f"Failed to save: {e}")

    def on_export_docx(self):
        if Document is None:
            messagebox.showerror(APP_NAME, "python-docx not installed. Run: pip install python-docx")
            return
        text = self.txt_out.get("1.0", tk.END).strip()
        if not text:
            messagebox.showinfo(APP_NAME, "There is no translated text to export.")
            return
        path = filedialog.asksaveasfilename(
            title="Export as Word",
            defaultextension=".docx",
            filetypes=[("Word document", "*.docx")],
        )
        if not path:
            return
        try:
            doc = Document()
            for para in text.split("\n"):
                p = doc.add_paragraph(para)
                for run in p.runs:
                    run.font.size = Pt(11)
            doc.save(path)
            self.status.set(f"Exported: {os.path.basename(path)}")
        except Exception as e:
            log_error(f"export_docx: {e}")
            messagebox.showerror(APP_NAME, f"Failed to export: {e}")

    def on_history_open(self, _event=None):
        sel = self.history.curselection()
        if not sel:
            return
        idx = sel[0]
        try:
            packet = self._settings.get("history", [])[idx]
            src = packet.get("src", "")
            dst = packet.get("dst", "")
            self.txt_in.delete("1.0", tk.END)
            self.txt_in.insert(tk.END, src)
            self.txt_out.delete("1.0", tk.END)
            self.txt_out.insert(tk.END, dst)
            self.status.set("Loaded from history.")
        except Exception:
            pass

    def _on_hist_motion(self, event):
        idx = self.history.nearest(event.y)
        try:
            packet = self._settings.get("history", [])[idx]
        except Exception:
            packet = None
        preview = (packet.get("src", "")[:200] + ("…" if len(packet.get("src", "")) > 200 else "")) if packet else ""
        if self._hist_tooltip:
            self._hist_tooltip.text = preview
        else:
            self._hist_tooltip = ToolTip(self.history, preview, delay=400)

    def _filter_history(self):
        q = (self.hist_query.get() or "").strip().lower()
        self._refresh_history_list(q)

    def _refresh_history_list(self, query: str | None = None):
        self.history.delete(0, tk.END)
        items = self._settings.get("history", [])
        for i, item in enumerate(items, 1):
            title = item["src"].splitlines()[0][:60] if item.get("src") else "(empty)"
            if query and query not in (item.get("src", "").lower() + item.get("dst", "").lower()):
                continue
            self.history.insert(tk.END, f"#{i}  {title}")

    def _delete_selected_history(self):
        sel = self.history.curselection()
        if not sel:
            return
        idx = sel[0]
        try:
            items = self._settings.get("history", [])
            if 0 <= idx < len(items):
                del items[idx]
                save_settings(self._settings)
                self._refresh_history_list(self.hist_query.get().strip().lower() or None)
        except Exception:
            pass

    def _delete_all_history(self):
        if messagebox.askyesno(APP_NAME, "Delete all history? This cannot be undone."):
            self._settings["history"] = []
            save_settings(self._settings)
            self._refresh_history_list()

    def on_change_lang(self):
        self.service.cfg.src = self._src_var.get()
        self.service.cfg.dest = self._dest_var.get()
        self._save_settings_only()

    def on_advanced(self):
        dlg = tk.Toplevel(self)
        dlg.title("Advanced settings")
        dlg.transient(self)
        dlg.grab_set()

        cfg = self.service.cfg
        frame = ttk.Frame(dlg, padding=12)
        frame.pack(fill=tk.BOTH, expand=True)

        ttk.Label(frame, text="Max chunk length (chars)").grid(row=0, column=0, sticky="w")
        e_chunk = ttk.Entry(frame)
        e_chunk.grid(row=0, column=1, sticky="ew", padx=8, pady=4)
        e_chunk.insert(0, str(cfg.max_chunk))

        ttk.Label(frame, text="Retries").grid(row=1, column=0, sticky="w")
        e_retries = ttk.Entry(frame)
        e_retries.grid(row=1, column=1, sticky="ew", padx=8, pady=4)
        e_retries.insert(0, str(cfg.retries))

        ttk.Label(frame, text="Backoff (base)").grid(row=2, column=0, sticky="w")
        e_backoff = ttk.Entry(frame)
        e_backoff.grid(row=2, column=1, sticky="ew", padx=8, pady=4)
        e_backoff.insert(0, str(cfg.backoff))

        frame.columnconfigure(1, weight=1)

        btns = ttk.Frame(frame)
        btns.grid(row=3, column=0, columnspan=2, pady=(10, 0))
        ttk.Button(btns, text="OK", command=lambda: self._apply_advanced(dlg, e_chunk, e_retries, e_backoff)).pack(side=tk.LEFT)
        ttk.Button(btns, text="Cancel", command=dlg.destroy).pack(side=tk.LEFT, padx=6)

    def _apply_advanced(self, dlg, e_chunk, e_retries, e_backoff):
        try:
            self.service.cfg.max_chunk = max(500, int(e_chunk.get()))
            self.service.cfg.retries = max(1, int(e_retries.get()))
            self.service.cfg.backoff = max(1.0, float(e_backoff.get()))
            self._save_settings_only()
            dlg.destroy()
            self.status.set("Advanced settings saved.")
        except Exception as e:
            messagebox.showerror(APP_NAME, f"Invalid settings: {e}")

    def on_diag(self):
        try:
            import platform
            import pkgutil
            py = sys.version.split(" ")[0]
            gt = "installed" if pkgutil.find_loader("googletrans") else "missing"
            docx = "installed" if Document is not None else "missing"
            messagebox.showinfo(
                APP_NAME + " — Diagnostics",
                f"Python: {py}\nPlatform: {platform.platform()}\ngoogletrans: {gt}\npython-docx: {docx}\nSettings: {SETTINGS_PATH}\nLog: {LOG_PATH}",
            )
        except Exception as e:
            messagebox.showerror(APP_NAME, f"Diagnostics failed: {e}")

    def on_about(self):
        messagebox.showinfo(
            APP_NAME,
            "EN→VI Translator (enhanced)\n"
            "\n• googletrans with retries & chunking"
            "\n• Background worker (no UI freeze)"
            "\n• History, file open/save, word/char counts"
            "\n\nTip: Ctrl+Enter translate, Ctrl+S save, Esc cancel",
        )

    def on_exit(self):
        self.destroy()

    # ---------- Background queue pump ----------
    def _poll_queue(self):
        try:
            while True:
                kind, payload = self._queue.get_nowait()
                if kind == "progress":
                    try:
                        v = int(payload or "0")
                    except Exception:
                        v = 0
                    self.pbar.config(value=v)
                    elapsed = time.time() - self._t0 if self._t0 else 0
                    self.status.set(f"Translating… {v}% | {elapsed:.1f}s")
                elif kind == "result":
                    self.txt_out.delete("1.0", tk.END)
                    self.txt_out.insert(tk.END, payload or "")
                    self.status.set("Done.")
                    self.pbar.config(value=100)
                    self.btn_translate.config(state=tk.NORMAL)
                    self.btn_cancel.config(state=tk.DISABLED)
                    self._save_session(self.txt_in.get("1.0", tk.END), payload or "")
                elif kind == "status":
                    self.status.set(payload or "")
                    self.btn_translate.config(state=tk.NORMAL)
                    self.btn_cancel.config(state=tk.DISABLED)
                elif kind == "error":
                    self.status.set("Error.")
                    self.btn_translate.config(state=tk.NORMAL)
                    self.btn_cancel.config(state=tk.DISABLED)
                    messagebox.showerror(APP_NAME, payload or "Unknown error")
        except queue.Empty:
            pass
        self.after(80, self._poll_queue)

    # ---------- History & session ----------
    def _append_history_item(self, src: str, dst: str):
        data = self._settings
        hist = data.setdefault("history", [])
        hist.insert(0, {"src": src[:10000], "dst": dst[:10000]})
        # keep last 50
        del hist[50:]
        save_settings(data)
        self._refresh_history_list(self.hist_query.get().strip().lower() or None)

    def _save_session(self, src_text: str, dst_text: str):
        data = self._settings
        data["last_src"] = src_text[:100000]
        data["last_dst"] = dst_text[:100000]
        data["src"] = self.service.cfg.src
        data["dest"] = self.service.cfg.dest
        save_settings(data)

    def _save_settings_only(self):
        data = self._settings
        data["src"] = self.service.cfg.src
        data["dest"] = self.service.cfg.dest
        data["max_chunk"] = self.service.cfg.max_chunk
        data["retries"] = self.service.cfg.retries
        data["backoff"] = self.service.cfg.backoff
        save_settings(data)

    def _load_last_session(self):
        data = self._settings
        if not data:
            return
        if data.get("last_src"):
            # Build editors after variables exist
            pass
        # Defer inserting text until widgets exist
        self.after(50, self._load_texts_deferred)
        # Populate initial history list
        self._refresh_history_list()

    def _load_texts_deferred(self):
        data = self._settings
        if data.get("last_src"):
            self.txt_in.insert(tk.END, data.get("last_src", ""))
        if data.get("last_dst"):
            self.txt_out.insert(tk.END, data.get("last_dst", ""))


# ------------------------------- CLI entry ----------------------------------

def translate_cli(args: List[str]) -> int:
    if not args:
        print('Usage: python en2vi_gui_plus.py "Your English text here"')
        return 1
    service = En2ViService()
    try:
        print(service.translate_text(" ".join(args)))
    except Exception as e:
        log_error(f"CLI: {e}")
        print(f"Error: {e}")
        return 2
    return 0


if __name__ == "__main__":
    if len(sys.argv) > 1:
        raise SystemExit(translate_cli(sys.argv[1:]))
    app = TranslatorApp()
    app.mainloop()
