"""
Word AI Toolbar - a floating toolbar that works alongside Microsoft Word.

Usage:
1. Run this script
2. Click "Open DOCX" to open a file in Word (or use an already-open document)
3. Select/highlight text normally in the Word window
4. Click "AI Rewrite Selection" on the toolbar
5. The selected text is replaced in-place with formatting preserved

The toolbar stays on top so you can always access it while working in Word.
"""

import os
import threading
import difflib
import json
import re
import unicodedata
import tkinter as tk
import tkinter.font as tkfont
from tkinter import filedialog, messagebox, ttk

import win32com.client
from openai import OpenAI

OPENAI_COMPAT_BASE_URL = os.getenv("OPENAI_BASE_URL", "http://127.0.0.1:11434/v1")
DEFAULT_MODEL = os.getenv("OPENAI_MODEL", "llama3.3")
MODEL_PRESETS = [
    DEFAULT_MODEL,
    "llama3.3",
    "qwen/qwen2.5-7b-instruct",
    "deepseek-chat",
    "meta-llama-3.1-8b-instruct",
]

SYSTEM_PROMPT = """
คุณคือ Professional AI Document Editor ผู้เชี่ยวชาญการปรับปรุงเอกสารใน Microsoft Word

กติกาผลลัพธ์:
- ถ้าเป็นคำสั่งแก้ไข/เขียนใหม่ ให้ตอบกลับเฉพาะข้อความใหม่ พร้อมใช้งานทันที
- ไม่ต้องมีคำเกริ่นหรือคำอธิบายเกินจำเป็น
- รักษาโทนภาษาให้สอดคล้องกับเนื้อหาเดิม
""".strip()

COMMANDS = [
    "Improve Writing",
    "Make Formal",
    "Make Casual",
    "Summarize",
    "Expand",
    "Shorten",
    "Fix Grammar",
    "Explain This",
]


def _unique_list(values):
    seen = set()
    out = []
    for item in values:
        if item and item not in seen:
            out.append(item)
            seen.add(item)
    return out


VERSION_SEPARATOR = "---VERSION---"

VERSION_LABELS = [
    "Formal",
    "Casual",
    "Concise",
    "Expanded",
    "Creative",
]

HIGHLIGHT_CHOICES = [
    "None",
    "Yellow",
    "Bright Green",
    "Turquoise",
    "Pink",
]

HIGHLIGHT_MAP = {
    "None": 0,
    "Yellow": 7,
    "Bright Green": 4,
    "Turquoise": 3,
    "Pink": 5,
}

SETTINGS_FILE = ".word_toolbar_settings.json"


def _build_prompt(command, selected_text, context_before, context_after,
                  document_type, user_custom_instruction, version_count=1):
    prompt = (
        f"คำสั่ง: {command}\n\n"
        f"ข้อความที่เลือก: {selected_text}\n\n"
        f"บริบทก่อนหน้า: {context_before}\n\n"
        f"บริบทถัดไป: {context_after}\n\n"
        f"ประเภทเอกสาร: {document_type}"
    )
    if user_custom_instruction:
        prompt += f"\n\nคำสั่งเพิ่มเติม: {user_custom_instruction}"

    if version_count > 1:
        labels = VERSION_LABELS[:version_count]
        label_list = ", ".join(labels)
        prompt += (
            f"\n\nสร้าง {version_count} เวอร์ชันในสไตล์ต่างกัน: {label_list}\n"
            f"คั่นแต่ละเวอร์ชันด้วยบรรทัด {VERSION_SEPARATOR} (อยู่บรรทัดเดียวโดด ๆ)\n"
            "ห้ามใส่หัวข้อหรือชื่อสไตล์ ให้เริ่มข้อความใหม่ทันที"
        )
    return prompt


def _normalize_model_text(text: str) -> str:
    """Normalize model output for better readability in Tk text widgets."""
    if not text:
        return ""
    cleaned = text.replace("\r\n", "\n").replace("\r", "\n")
    cleaned = unicodedata.normalize("NFC", cleaned)
    # Remove zero-width/control marks that often cause layout oddities.
    for mark in ("\u200b", "\u200c", "\u200d", "\u2060", "\ufeff"):
        cleaned = cleaned.replace(mark, "")
    cleaned = "\n".join(line.rstrip() for line in cleaned.split("\n"))
    # Remove whitespace-only lines that look like empty text.
    cleaned = re.sub(r"(?m)^[ \t]+$", "", cleaned)
    # Keep paragraph breaks, but avoid excessive empty lines.
    cleaned = re.sub(r"\n{3,}", "\n\n", cleaned)
    return cleaned.strip()


def _parse_versions(raw_text: str, expected: int) -> list[str]:
    """Split a single model response into multiple versions using the delimiter."""
    parts = [_normalize_model_text(p) for p in raw_text.split(VERSION_SEPARATOR)]
    parts = [p for p in parts if p]
    if len(parts) >= expected:
        return parts[:expected]
    # Fallback: if model didn't use delimiter, return the whole text as one version
    fallback = _normalize_model_text(raw_text)
    return parts if parts else ([fallback] if fallback else [])


def _sanitize(text: str) -> str:
    return text.rstrip("\r\x07")


def _openai_compat_client() -> OpenAI:
    api_key = os.getenv("OPENAI_API_KEY")
    if not api_key and OPENAI_COMPAT_BASE_URL.startswith(("http://127.0.0.1", "http://localhost")):
        api_key = "ollama"
    if not api_key:
        raise RuntimeError("OPENAI_API_KEY is required for non-local providers")
    return OpenAI(api_key=api_key, base_url=OPENAI_COMPAT_BASE_URL)


class WordToolbar:
    def __init__(self, root: tk.Tk):
        self.root = root
        self.root.title("Word AI Professional Toolbar")
        self.root.attributes("-topmost", True)        # Always on top
        self.root.resizable(True, True)
        self.root.geometry("1060x760")

        self.word = None
        self.doc = None
        self.model_values = _unique_list(MODEL_PRESETS)
        self.pending_snapshot = None
        self.generated_versions = []
        self.current_result_index = 0
        self.result_text_widgets = []
        self.last_mirror_signature = None

        self.command_var = tk.StringVar(value="Improve Writing")
        self.model_var = tk.StringVar(value=DEFAULT_MODEL)
        self.doc_type_var = tk.StringVar(value="เอกสารทั่วไป")
        self.custom_var = tk.StringVar(value="")
        self.require_approval_var = tk.BooleanVar(value=True)
        self.compare_before_apply_var = tk.BooleanVar(value=True)
        self.highlight_apply_var = tk.BooleanVar(value=True)
        self.highlight_color_var = tk.StringVar(value="Yellow")
        self.merge_formatting_var = tk.BooleanVar(value=True)
        self.version_count_var = tk.IntVar(value=3)
        self.live_mirror_var = tk.BooleanVar(value=True)
        self.result_font_var = tk.StringVar(value="Segoe UI")
        self.result_font_size_var = tk.IntVar(value=11)
        self.status_var = tk.StringVar(value="Ready — open or connect to a Word document")
        self.result_font_choices = sorted(set(tkfont.families(self.root)))
        self._loading_font_settings = False

        self._default_result_font = self._preferred_result_font()
        self._default_result_font_size = 11
        self.result_font_var.set(self._default_result_font)
        self.result_font_size_var.set(self._default_result_font_size)
        self._load_ui_settings()

        self.result_font_var.trace_add("write", lambda *_: self._on_result_font_changed())
        self.result_font_size_var.trace_add("write", lambda *_: self._on_result_font_changed())
        self.highlight_apply_var.trace_add("write", lambda *_: self._save_ui_settings())
        self.highlight_color_var.trace_add("write", lambda *_: self._save_ui_settings())
        self.merge_formatting_var.trace_add("write", lambda *_: self._save_ui_settings())

        self._init_theme()

        self._build_ui()
        self.root.protocol("WM_DELETE_WINDOW", self.on_close)
        self.root.after(350, self._mirror_loop)

    def _init_theme(self):
        style = ttk.Style(self.root)
        for theme_name in ("vista", "clam", "default"):
            try:
                style.theme_use(theme_name)
                break
            except tk.TclError:
                continue

    # ── UI ──────────────────────────────────────────────────────────────
    def _build_ui(self):
        main = ttk.Frame(self.root, padding=10)
        main.pack(fill=tk.BOTH, expand=True)

        top = ttk.Frame(main)
        top.pack(fill=tk.X)
        ttk.Button(top, text="Open DOCX in Word", command=self.open_docx).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(top, text="Connect to Open Word", command=self.connect_word).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(top, text="Save", command=self.save).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(top, text="Refresh Selection", command=self.load_selection).pack(side=tk.LEFT)

        settings = ttk.LabelFrame(main, text="AI Settings", padding=10)
        settings.pack(fill=tk.X, pady=(10, 8))
        settings.columnconfigure(1, weight=1)
        settings.columnconfigure(3, weight=1)

        ttk.Label(settings, text="Command:").grid(row=0, column=0, sticky="w", padx=(0, 6), pady=4)
        ttk.Combobox(settings, textvariable=self.command_var, values=COMMANDS,
                     state="readonly", width=24).grid(row=0, column=1, sticky="ew", pady=4)

        ttk.Label(settings, text="Model / Version:").grid(row=0, column=2, sticky="w", padx=(12, 6), pady=4)
        ttk.Combobox(settings, textvariable=self.model_var, values=self.model_values,
                     width=28).grid(row=0, column=3, sticky="ew", pady=4)

        ttk.Label(settings, text="Document Type:").grid(row=1, column=0, sticky="w", padx=(0, 6), pady=4)
        ttk.Entry(settings, textvariable=self.doc_type_var).grid(row=1, column=1, sticky="ew", pady=4)

        ttk.Label(settings, text="Custom Instruction:").grid(row=1, column=2, sticky="w", padx=(12, 6), pady=4)
        ttk.Entry(settings, textvariable=self.custom_var).grid(row=1, column=3, sticky="ew", pady=4)

        options = ttk.Frame(settings)
        options.grid(row=2, column=0, columnspan=4, sticky="ew", pady=(6, 0))
        ttk.Checkbutton(options, text="Approve before edit", variable=self.require_approval_var).pack(side=tk.LEFT)
        ttk.Checkbutton(options, text="Compare before apply", variable=self.compare_before_apply_var).pack(
            side=tk.LEFT, padx=(12, 0)
        )
        ttk.Label(options, text="Output formats:").pack(side=tk.LEFT, padx=(16, 6))
        ttk.Spinbox(options, from_=1, to=5, textvariable=self.version_count_var,
                    width=4).pack(side=tk.LEFT)
        ttk.Checkbutton(options, text="Highlight applied text", variable=self.highlight_apply_var).pack(
            side=tk.LEFT, padx=(16, 0)
        )
        ttk.Combobox(
            options,
            textvariable=self.highlight_color_var,
            values=HIGHLIGHT_CHOICES,
            state="readonly",
            width=12,
        ).pack(side=tk.LEFT, padx=(6, 0))
        ttk.Checkbutton(options, text="Merge formatting with source", variable=self.merge_formatting_var).pack(
            side=tk.LEFT, padx=(16, 0)
        )
        ttk.Checkbutton(options, text="Mirror selected text in realtime", variable=self.live_mirror_var).pack(
            side=tk.LEFT, padx=(16, 0)
        )

        actions = ttk.Frame(main)
        actions.pack(fill=tk.X, pady=(0, 8))
        self.rewrite_btn = ttk.Button(actions, text="Generate AI Versions", command=self.rewrite_selection)
        self.rewrite_btn.pack(side=tk.LEFT, fill=tk.X, expand=True, ipady=5, padx=(0, 6))
        self.apply_btn = ttk.Button(actions, text="Apply Selected Version", command=self.apply_selected_version)
        self.apply_btn.pack(side=tk.LEFT, fill=tk.X, expand=True, ipady=5)
        self.apply_btn.config(state=tk.DISABLED)

        content = ttk.Panedwindow(main, orient=tk.HORIZONTAL)
        content.pack(fill=tk.BOTH, expand=True)

        left = ttk.LabelFrame(content, text="Live Selection Mirror", padding=8)
        right = ttk.LabelFrame(content, text="Generated Result", padding=8)
        content.add(left, weight=1)
        content.add(right, weight=1)

        self.selection_text = tk.Text(left, wrap=tk.WORD, height=18, font=("Segoe UI", 10))
        sel_scroll = ttk.Scrollbar(left, command=self.selection_text.yview)
        self.selection_text.configure(yscrollcommand=sel_scroll.set)
        sel_scroll.pack(side=tk.RIGHT, fill=tk.Y)
        self.selection_text.pack(fill=tk.BOTH, expand=True)

        right.columnconfigure(0, weight=1)
        right.rowconfigure(1, weight=1)

        result_style = ttk.Frame(right)
        result_style.grid(row=0, column=0, sticky="ew", pady=(0, 6))
        ttk.Label(result_style, text="Font:").pack(side=tk.LEFT)
        ttk.Combobox(
            result_style,
            textvariable=self.result_font_var,
            values=self.result_font_choices,
            state="readonly",
            width=24,
        ).pack(side=tk.LEFT, padx=(6, 12))
        ttk.Label(result_style, text="Size:").pack(side=tk.LEFT)
        ttk.Spinbox(
            result_style,
            from_=8,
            to=36,
            textvariable=self.result_font_size_var,
            width=5,
        ).pack(side=tk.LEFT, padx=(6, 0))
        ttk.Button(result_style, text="Restore default", command=self._restore_default_result_font).pack(
            side=tk.LEFT, padx=(10, 0)
        )

        self.result_mode_notebook = ttk.Notebook(right)
        self.result_mode_notebook.grid(row=1, column=0, sticky="nsew")

        self.compare_each_frame = ttk.Frame(self.result_mode_notebook)
        self.compare_original_frame = ttk.Frame(self.result_mode_notebook)
        self.result_mode_notebook.add(self.compare_each_frame, text="Compare each all result")
        self.result_mode_notebook.add(self.compare_original_frame, text="Compare result with original")

        self.compare_each_frame.columnconfigure(0, weight=1)
        self.compare_each_frame.rowconfigure(0, weight=1)
        self.compare_original_frame.columnconfigure(0, weight=1)
        self.compare_original_frame.rowconfigure(0, weight=1)

        self.result_notebook_each = ttk.Notebook(self.compare_each_frame)
        self.result_notebook_each.grid(row=0, column=0, sticky="nsew")
        self.result_notebook_each.bind("<<NotebookTabChanged>>", self._on_result_tab_changed)

        self.result_notebook_with_original = ttk.Notebook(self.compare_original_frame)
        self.result_notebook_with_original.grid(row=0, column=0, sticky="nsew")
        self.result_notebook_with_original.bind("<<NotebookTabChanged>>", self._on_result_tab_changed)

        fmt = ttk.LabelFrame(main, text="Source Formatting", padding=8)
        fmt.pack(fill=tk.BOTH, expand=False, pady=(8, 0))
        self.format_text = tk.Text(fmt, wrap=tk.WORD, height=7, font=("Consolas", 10))
        fmt_scroll = ttk.Scrollbar(fmt, command=self.format_text.yview)
        self.format_text.configure(yscrollcommand=fmt_scroll.set)
        fmt_scroll.pack(side=tk.RIGHT, fill=tk.Y)
        self.format_text.pack(fill=tk.BOTH, expand=True)

        ttk.Label(main, textvariable=self.status_var, padding=(0, 8, 0, 0)).pack(fill=tk.X)

    # ── Helpers ─────────────────────────────────────────────────────────
    def _set_status(self, msg: str):
        self.status_var.set(msg)
        self.root.update_idletasks()

    def _safe_int(self, value, default):
        try:
            return int(value)
        except Exception:
            return default

    def _ensure_word(self, create=False):
        """Connect to running Word or start a new instance."""
        if self.word is not None:
            try:
                _ = self.word.Documents.Count     # test if COM link is alive
                return
            except Exception:
                self.word = None
                self.doc = None

        try:
            self.word = win32com.client.GetObject(Class="Word.Application")
        except Exception:
            if not create:
                raise RuntimeError(
                    "Microsoft Word is not running.\n"
                    "Open Word first, or click 'Open DOCX in Word'.")
            self.word = win32com.client.Dispatch("Word.Application")

        self.word.Visible = True

    def _active_doc(self):
        self._ensure_word()
        if self.word.Documents.Count == 0:
            raise RuntimeError("No document is open in Word.")
        self.doc = self.word.ActiveDocument
        return self.doc

    def _get_selection_range(self):
        self._active_doc()
        sel = self.word.Selection
        if sel is None:
            raise RuntimeError("No selection in Word.")
        rng = sel.Range
        text = _sanitize(rng.Text)
        if not text.strip() or rng.Start >= rng.End:
            raise RuntimeError(
                "No text highlighted in Word.\n\n"
                "Go to the Word window, drag to select text, "
                "then come back and click the button.")
        return rng, text

    def _extract_formatting(self, rng):
        return {
            "style_name": str(rng.Style),
            "font_name": str(rng.Font.Name),
            "font_size": float(rng.Font.Size or 0),
            "bold": self._safe_int(rng.Font.Bold, 0),
            "italic": self._safe_int(rng.Font.Italic, 0),
            "color": self._safe_int(rng.Font.Color, 0),
            "alignment": self._safe_int(rng.ParagraphFormat.Alignment, 0),
        }

    def _formatting_to_text(self, info):
        bold_text = "Yes" if info.get("bold") == -1 else "No"
        italic_text = "Yes" if info.get("italic") == -1 else "No"
        return (
            f"Style: {info.get('style_name')}\n"
            f"Font: {info.get('font_name')}\n"
            f"Font Size: {info.get('font_size')}\n"
            f"Bold: {bold_text}\n"
            f"Italic: {italic_text}\n"
            f"Color Code: {info.get('color')}\n"
            f"Paragraph Alignment: {info.get('alignment')}"
        )

    def _capture_selection_snapshot(self):
        rng, selected_text = self._get_selection_range()
        start_pos = int(rng.Start)
        end_pos = int(rng.End)
        doc = self.doc
        ctx_start = max(0, start_pos - 400)
        ctx_end = min(doc.Content.End, end_pos + 400)
        context_before = doc.Range(ctx_start, start_pos).Text
        context_after = doc.Range(end_pos, ctx_end).Text
        return {
            "doc_fullname": str(doc.FullName),
            "start": start_pos,
            "end": end_pos,
            "selected_text": selected_text,
            "context_before": context_before,
            "context_after": context_after,
            "formatting": self._extract_formatting(rng),
        }

    def _update_selection_views(self, selected_text, formatting):
        self.selection_text.delete("1.0", tk.END)
        self.selection_text.insert("1.0", selected_text)
        self.format_text.delete("1.0", tk.END)
        self.format_text.insert("1.0", self._formatting_to_text(formatting))

    def _clear_versions(self):
        self.generated_versions = []
        self.current_result_index = 0
        self.result_text_widgets = []
        for tab_id in self.result_notebook_each.tabs():
            self.result_notebook_each.forget(tab_id)
        for tab_id in self.result_notebook_with_original.tabs():
            self.result_notebook_with_original.forget(tab_id)
        self.apply_btn.config(state=tk.DISABLED)

    def _result_font(self, bold=False):
        family = self.result_font_var.get().strip() or self._default_result_font
        size = self._safe_int(self.result_font_size_var.get(), 11)
        size = max(8, min(36, size))
        if bold:
            return (family, size, "bold")
        return (family, size)

    def _preferred_result_font(self) -> str:
        # Prefer Thai-friendly fonts when available.
        candidates = [
            "Leelawadee UI",
            "TH Sarabun New",
            "Tahoma",
            "Noto Sans Thai",
            "Segoe UI",
        ]
        available = set(self.result_font_choices)
        for name in candidates:
            if name in available:
                return name
        return "Segoe UI"

    def _settings_path(self) -> str:
        return os.path.join(os.path.dirname(__file__), SETTINGS_FILE)

    def _load_ui_settings(self):
        path = self._settings_path()
        if not os.path.exists(path):
            return
        try:
            with open(path, "r", encoding="utf-8") as f:
                data = json.load(f)
        except Exception:
            return

        self._loading_font_settings = True
        try:
            family = str(data.get("result_font_family", self._default_result_font)).strip()
            size = self._safe_int(data.get("result_font_size", self._default_result_font_size), self._default_result_font_size)
            if family in set(self.result_font_choices):
                self.result_font_var.set(family)
            else:
                self.result_font_var.set(self._default_result_font)
            self.result_font_size_var.set(max(8, min(36, size)))
            self.highlight_apply_var.set(bool(data.get("highlight_apply", True)))
            color = str(data.get("highlight_color", "Yellow"))
            self.highlight_color_var.set(color if color in HIGHLIGHT_CHOICES else "Yellow")
            self.merge_formatting_var.set(bool(data.get("merge_formatting", True)))
        finally:
            self._loading_font_settings = False

    def _save_ui_settings(self):
        data = {
            "result_font_family": self.result_font_var.get().strip() or self._default_result_font,
            "result_font_size": max(8, min(36, self._safe_int(self.result_font_size_var.get(), self._default_result_font_size))),
            "highlight_apply": bool(self.highlight_apply_var.get()),
            "highlight_color": self.highlight_color_var.get(),
            "merge_formatting": bool(self.merge_formatting_var.get()),
        }
        try:
            with open(self._settings_path(), "w", encoding="utf-8") as f:
                json.dump(data, f, ensure_ascii=True, indent=2)
        except Exception:
            pass

    def _restore_default_result_font(self):
        self._loading_font_settings = True
        try:
            self.result_font_var.set(self._default_result_font)
            self.result_font_size_var.set(self._default_result_font_size)
        finally:
            self._loading_font_settings = False
        self._refresh_result_fonts()
        self._save_ui_settings()

    def _on_result_font_changed(self):
        if self._loading_font_settings:
            return
        self._refresh_result_fonts()
        self._save_ui_settings()

    def _refresh_result_fonts(self):
        normal_font = self._result_font(bold=False)
        bold_font = self._result_font(bold=True)
        alive_widgets = []
        for widget in self.result_text_widgets:
            try:
                if widget.winfo_exists():
                    widget.configure(font=normal_font)
                    widget.tag_configure("changed", font=bold_font)
                    alive_widgets.append(widget)
            except Exception:
                continue
        self.result_text_widgets = alive_widgets

    def _selected_result_index(self) -> int:
        mode_index = self.result_mode_notebook.index("current") if self.result_mode_notebook.tabs() else 0
        active = self.result_notebook_each if mode_index == 0 else self.result_notebook_with_original
        if not active.tabs():
            return 0
        try:
            return active.index("current")
        except Exception:
            return 0

    def _on_result_tab_changed(self, event):
        source = event.widget
        try:
            idx = source.index("current")
        except Exception:
            return

        self.current_result_index = idx
        other = self.result_notebook_with_original if source == self.result_notebook_each else self.result_notebook_each
        if other.tabs() and idx < len(other.tabs()):
            try:
                other.select(idx)
            except Exception:
                pass

    def _fill_diff_columns(self, original_text: str, edited_text: str, old_view: tk.Text, new_view: tk.Text):
        for w in (old_view, new_view):
            w.tag_configure("removed", background="#ffe3e3", foreground="#8b0000")
            w.tag_configure("added", background="#e6ffe9", foreground="#0b6e2b")
            w.tag_configure("changed", font=self._result_font(bold=True))

        matcher = difflib.SequenceMatcher(None, original_text, edited_text)
        opcodes = matcher.get_opcodes()
        self._insert_diff_text(old_view, original_text, opcodes, side="old")
        self._insert_diff_text(new_view, edited_text, opcodes, side="new")

        old_view.config(state=tk.DISABLED)
        new_view.config(state=tk.DISABLED)

    def _create_text_with_scroll(self, parent, font=None):
        text_widget = tk.Text(
            parent,
            wrap=tk.WORD,
            font=font or self._result_font(),
            spacing1=0,
            spacing2=0,
            spacing3=0,
        )
        scroll = ttk.Scrollbar(parent, command=text_widget.yview)
        text_widget.configure(yscrollcommand=scroll.set)
        scroll.pack(side=tk.RIGHT, fill=tk.Y)
        text_widget.pack(fill=tk.BOTH, expand=True)
        self.result_text_widgets.append(text_widget)
        return text_widget

    def _estimate_widget_height(self, text: str, width_chars: int = 90) -> int:
        lines = 0
        for row in (text or "").split("\n"):
            seg_len = max(1, len(row))
            lines += max(1, (seg_len + width_chars - 1) // width_chars)
        return max(8, min(28, lines + 1))

    def _populate_result_tabs(self, versions):
        original_text = _normalize_model_text((self.pending_snapshot or {}).get("selected_text", ""))

        for idx, text in enumerate(versions):
            text = _normalize_model_text(text)
            tab_title = f"Result {idx + 1}"
            text_height = self._estimate_widget_height(text)

            # Mode 1: compare each result (single result viewer)
            each_tab = ttk.Frame(self.result_notebook_each)
            self.result_notebook_each.add(each_tab, text=tab_title)
            each_text = self._create_text_with_scroll(each_tab)
            each_text.configure(height=text_height)
            each_text.insert("1.0", text)
            each_text.config(state=tk.DISABLED)

            # Mode 2: compare selected result with original in 2 columns
            compare_tab = ttk.Frame(self.result_notebook_with_original)
            compare_tab.columnconfigure(0, weight=1)
            compare_tab.columnconfigure(1, weight=1)
            compare_tab.rowconfigure(0, weight=1)
            self.result_notebook_with_original.add(compare_tab, text=tab_title)

            original_box = ttk.LabelFrame(compare_tab, text="Original", padding=6)
            result_box = ttk.LabelFrame(compare_tab, text="Recommended result", padding=6)
            original_box.grid(row=0, column=0, sticky="nsew", padx=(0, 4))
            result_box.grid(row=0, column=1, sticky="nsew", padx=(4, 0))

            old_view = self._create_text_with_scroll(original_box)
            new_view = self._create_text_with_scroll(result_box)
            compare_height = self._estimate_widget_height(original_text + "\n" + text)
            old_view.configure(height=compare_height)
            new_view.configure(height=compare_height)
            self._fill_diff_columns(original_text, text, old_view, new_view)

    def _highlight_value(self) -> int:
        return HIGHLIGHT_MAP.get(self.highlight_color_var.get(), HIGHLIGHT_MAP["Yellow"])

    def _insert_diff_text(self, widget: tk.Text, text: str, opcodes, side: str):
        for tag, i1, i2, j1, j2 in opcodes:
            if side == "old":
                segment = text[i1:i2]
                if not segment:
                    continue
                if tag == "equal":
                    widget.insert(tk.END, segment)
                elif tag == "delete":
                    widget.insert(tk.END, segment, ("removed",))
                elif tag == "replace":
                    widget.insert(tk.END, segment, ("changed", "removed"))
            else:
                segment = text[j1:j2]
                if not segment:
                    continue
                if tag == "equal":
                    widget.insert(tk.END, segment)
                elif tag == "insert":
                    widget.insert(tk.END, segment, ("added",))
                elif tag == "replace":
                    widget.insert(tk.END, segment, ("changed", "added"))

    def _confirm_apply_diff(self, original_text: str, edited_text: str) -> bool:
        dlg = tk.Toplevel(self.root)
        dlg.title("Compare Before Apply")
        dlg.geometry("1100x680")
        dlg.transient(self.root)

        main = ttk.Frame(dlg, padding=10)
        main.pack(fill=tk.BOTH, expand=True)

        ttk.Label(
            main,
            text="Review changes. Red = removed from original, Green = added in edited, Bold = modified.",
        ).pack(anchor="w", pady=(0, 8))

        result = {"apply": False}

        top_actions = ttk.Frame(main)
        top_actions.pack(fill=tk.X, pady=(0, 8))

        def _cancel():
            dlg.destroy()

        def _apply():
            result["apply"] = True
            dlg.destroy()

        ttk.Button(top_actions, text="Apply Changes", command=_apply).pack(side=tk.RIGHT)
        ttk.Button(top_actions, text="Cancel", command=_cancel).pack(side=tk.RIGHT, padx=(0, 8))

        pane = ttk.Panedwindow(main, orient=tk.HORIZONTAL)
        pane.pack(fill=tk.BOTH, expand=True)

        left = ttk.LabelFrame(pane, text="Original", padding=8)
        right = ttk.LabelFrame(pane, text="Edited", padding=8)
        pane.add(left, weight=1)
        pane.add(right, weight=1)

        old_view = tk.Text(left, wrap=tk.WORD, font=self._result_font())
        new_view = tk.Text(right, wrap=tk.WORD, font=self._result_font())

        old_scroll = ttk.Scrollbar(left, command=old_view.yview)
        new_scroll = ttk.Scrollbar(right, command=new_view.yview)
        old_view.configure(yscrollcommand=old_scroll.set)
        new_view.configure(yscrollcommand=new_scroll.set)

        old_scroll.pack(side=tk.RIGHT, fill=tk.Y)
        old_view.pack(fill=tk.BOTH, expand=True)
        new_scroll.pack(side=tk.RIGHT, fill=tk.Y)
        new_view.pack(fill=tk.BOTH, expand=True)

        for w in (old_view, new_view):
            w.tag_configure("removed", background="#ffe3e3", foreground="#8b0000")
            w.tag_configure("added", background="#e6ffe9", foreground="#0b6e2b")
            w.tag_configure("changed", font=self._result_font(bold=True))

        matcher = difflib.SequenceMatcher(None, original_text, edited_text)
        opcodes = matcher.get_opcodes()
        self._insert_diff_text(old_view, original_text, opcodes, side="old")
        self._insert_diff_text(new_view, edited_text, opcodes, side="new")

        old_view.config(state=tk.DISABLED)
        new_view.config(state=tk.DISABLED)

        dlg.grab_set()
        self.root.wait_window(dlg)
        return result["apply"]

    def _mirror_loop(self):
        try:
            if self.live_mirror_var.get():
                snapshot = self._capture_selection_snapshot()
                signature = (snapshot["doc_fullname"], snapshot["start"], snapshot["end"], snapshot["selected_text"])
                if signature != self.last_mirror_signature:
                    self.last_mirror_signature = signature
                    self._update_selection_views(snapshot["selected_text"], snapshot["formatting"])
        except Exception:
            pass
        finally:
            self.root.after(350, self._mirror_loop)

    # ── Actions ─────────────────────────────────────────────────────────
    def connect_word(self):
        try:
            self._ensure_word(create=False)
            if self.word.Documents.Count > 0:
                self.doc = self.word.ActiveDocument
                self._set_status(f"Connected to: {self.doc.Name}")
            else:
                self._set_status("Connected to Word (no document open)")
        except Exception as exc:
            messagebox.showerror("Connect Error", str(exc))

    def open_docx(self):
        path = filedialog.askopenfilename(
            title="Open DOCX in Word",
            filetypes=[("Word Document", "*.docx *.doc")],
        )
        if not path:
            return
        try:
            self._ensure_word(create=True)
            self.doc = self.word.Documents.Open(os.path.abspath(path))
            self.word.Visible = True
            self.word.Activate()
            self._set_status(f"Opened: {os.path.basename(path)}")
        except Exception as exc:
            messagebox.showerror("Open Error", str(exc))

    def save(self):
        try:
            doc = self._active_doc()
            doc.Save()
            self._set_status("Saved")
        except Exception as exc:
            messagebox.showerror("Save Error", str(exc))

    def load_selection(self):
        try:
            snapshot = self._capture_selection_snapshot()
            self.pending_snapshot = snapshot
            self._update_selection_views(snapshot["selected_text"], snapshot["formatting"])
            self._set_status(f"Loaded {len(snapshot['selected_text'])} chars from Word selection")
        except Exception as exc:
            messagebox.showwarning("Selection", str(exc))

    def rewrite_selection(self):
        """Read selection from Word, generate one or many AI versions, optionally wait for approval."""
        try:
            snapshot = self._capture_selection_snapshot()
        except Exception as exc:
            messagebox.showwarning("Selection", str(exc))
            return

        version_count = max(1, min(5, self.version_count_var.get()))

        user_prompt = _build_prompt(
            command=self.command_var.get().strip() or "Improve Writing",
            selected_text=snapshot["selected_text"],
            context_before=snapshot["context_before"],
            context_after=snapshot["context_after"],
            document_type=self.doc_type_var.get().strip() or "เอกสารทั่วไป",
            user_custom_instruction=self.custom_var.get().strip(),
            version_count=version_count,
        )

        self.pending_snapshot = snapshot
        self._clear_versions()

        self._set_status("Generating...")
        self.rewrite_btn.config(state=tk.DISABLED)

        def _do_api_call():
            try:
                client = _openai_compat_client()
                model_name = self.model_var.get().strip() or DEFAULT_MODEL
                max_tok = 1400 * version_count  # scale token budget
                response = client.chat.completions.create(
                    model=model_name,
                    messages=[
                        {"role": "system", "content": SYSTEM_PROMPT},
                        {"role": "user", "content": user_prompt},
                    ],
                    temperature=0.5,
                    top_p=0.85,
                    max_tokens=max_tok,
                )
                raw = (response.choices[0].message.content or "").strip()
                if not raw:
                    raise RuntimeError("Model returned empty text")
                versions = _parse_versions(raw, version_count)
                if not versions:
                    raise RuntimeError("Model returned unreadable/empty text")
                self.root.after(0, lambda: self._on_versions_ready(versions))

            except Exception as exc:
                self.root.after(0, lambda e=exc: self._on_rewrite_error(e))

        threading.Thread(target=_do_api_call, daemon=True).start()

    def _on_versions_ready(self, versions):
        self.generated_versions = versions
        self.current_result_index = 0
        self._populate_result_tabs(versions)
        if self.result_notebook_each.tabs():
            self.result_notebook_each.select(0)
        if self.result_notebook_with_original.tabs():
            self.result_notebook_with_original.select(0)
        self.rewrite_btn.config(state=tk.NORMAL)

        if self.require_approval_var.get():
            self.apply_btn.config(state=tk.NORMAL)
            self._set_status("Versions ready. Review and approve before applying.")
        else:
            self._apply_version(0, auto_mode=True)

    def apply_selected_version(self):
        if not self.generated_versions:
            messagebox.showwarning("Apply", "No generated version to apply.")
            return

        if self.pending_snapshot is None:
            messagebox.showwarning("Apply", "Selection snapshot expired. Please generate again.")
            return

        index = self._selected_result_index()

        if self.compare_before_apply_var.get():
            original_text = self.pending_snapshot.get("selected_text", "")
            edited_text = self.generated_versions[index]
            if not self._confirm_apply_diff(original_text, edited_text):
                self._set_status("Apply canceled")
                return

        self._apply_version(index, auto_mode=False)

    def _apply_version(self, index, auto_mode=False):
        try:
            if self.pending_snapshot is None:
                raise RuntimeError("Selection snapshot expired. Please reload selection and generate again.")

            new_text = self.generated_versions[index]
            self._active_doc()
            if str(self.doc.FullName) != self.pending_snapshot["doc_fullname"]:
                raise RuntimeError("Active document changed. Please regenerate from current document.")

            start_pos = self.pending_snapshot["start"]
            end_pos = self.pending_snapshot["end"]
            fmt = self.pending_snapshot["formatting"]

            target = self.doc.Range(start_pos, end_pos)
            target.Text = new_text

            updated = self.doc.Range(start_pos, start_pos + len(new_text))
            if self.merge_formatting_var.get():
                try:
                    updated.Style = fmt["style_name"]
                except Exception:
                    pass
                updated.Font.Name = fmt["font_name"]
                updated.Font.Size = fmt["font_size"]
                updated.Font.Bold = fmt["bold"]
                updated.Font.Italic = fmt["italic"]
                updated.Font.Color = fmt["color"]
                updated.ParagraphFormat.Alignment = fmt["alignment"]

            if self.highlight_apply_var.get():
                updated.HighlightColorIndex = self._highlight_value()
            else:
                updated.HighlightColorIndex = HIGHLIGHT_MAP["None"]

            self._update_selection_views(new_text, fmt)
            self.pending_snapshot = None
            self._clear_versions()

            if auto_mode:
                self._set_status("Rewrite completed ✓ (auto-applied without approval)")
            else:
                self._set_status("Rewrite completed ✓")
        except Exception as exc:
            messagebox.showerror("Apply Error", str(exc))
            self._set_status("Apply failed")
        finally:
            self.rewrite_btn.config(state=tk.NORMAL)
            self.apply_btn.config(state=tk.NORMAL if self.generated_versions else tk.DISABLED)

    def _on_rewrite_error(self, exc):
        messagebox.showerror("AI Error", str(exc))
        self._set_status("Rewrite failed")
        self.rewrite_btn.config(state=tk.NORMAL)

    def on_close(self):
        # Don't close Word — user may still be using it
        self.root.destroy()


def main():
    root = tk.Tk()
    WordToolbar(root)
    root.mainloop()


if __name__ == "__main__":
    main()
