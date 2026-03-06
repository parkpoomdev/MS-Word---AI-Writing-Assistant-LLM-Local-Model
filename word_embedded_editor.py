import os
import ctypes
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

import win32com.client
from openai import OpenAI

OPENAI_COMPAT_BASE_URL = os.getenv("OPENAI_BASE_URL", "http://127.0.0.1:11434/v1")
DEFAULT_MODEL = os.getenv("OPENAI_MODEL", "llama3.3")

GWL_STYLE = -16
WS_CHILD = 0x40000000
WS_VISIBLE = 0x10000000
WS_CAPTION = 0x00C00000
WS_THICKFRAME = 0x00040000
WS_MINIMIZE = 0x20000000
WS_MAXIMIZEBOX = 0x00010000
WS_SYSMENU = 0x00080000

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


def _build_prompt(command, selected_text, context_before, context_after, document_type, user_custom_instruction):
    prompt = (
        f"คำสั่ง: {command}\n\n"
        f"ข้อความที่เลือก: {selected_text}\n\n"
        f"บริบทก่อนหน้า: {context_before}\n\n"
        f"บริบทถัดไป: {context_after}\n\n"
        f"ประเภทเอกสาร: {document_type}"
    )
    if user_custom_instruction:
        prompt += f"\n\nคำสั่งเพิ่มเติม: {user_custom_instruction}"
    return prompt


def _sanitize_selection_text(text: str) -> str:
    return text.rstrip("\r\x07")


def _openai_compat_client() -> OpenAI:
    api_key = os.getenv("OPENAI_API_KEY")
    if not api_key and OPENAI_COMPAT_BASE_URL.startswith(("http://127.0.0.1", "http://localhost")):
        api_key = "ollama"
    if not api_key:
        raise RuntimeError("OPENAI_API_KEY is required for non-local providers")
    return OpenAI(api_key=api_key, base_url=OPENAI_COMPAT_BASE_URL)


class EmbeddedWordEditor:
    def __init__(self, root: tk.Tk):
        self.root = root
        self.root.title("MS Word Embedded AI Editor")
        self.root.geometry("1280x820")

        self.word = None
        self.doc = None
        self.word_hwnd = None
        self.current_path = None
        self.last_selection_start = None
        self.last_selection_end = None
        self.last_selection_text = ""
        self.last_selection_doc = None

        self.command_var = tk.StringVar(value="Improve Writing")
        self.model_var = tk.StringVar(value=DEFAULT_MODEL)
        self.document_type_var = tk.StringVar(value="เอกสารทั่วไป")
        self.custom_instruction_var = tk.StringVar(value="")
        self.status_var = tk.StringVar(value="Ready")

        self._build_ui()
        self.root.protocol("WM_DELETE_WINDOW", self.on_close)
        self.root.after(250, self._track_selection)

    def _build_ui(self):
        top = ttk.Frame(self.root, padding=8)
        top.pack(fill=tk.X)

        ttk.Button(top, text="Open DOCX", command=self.open_docx).pack(side=tk.LEFT)
        ttk.Button(top, text="Save", command=self.save_docx).pack(side=tk.LEFT, padx=(8, 0))
        ttk.Button(top, text="Save As", command=self.save_as_docx).pack(side=tk.LEFT, padx=(8, 0))

        ttk.Label(top, text="Command:").pack(side=tk.LEFT, padx=(18, 6))
        ttk.Combobox(top, textvariable=self.command_var, values=COMMANDS, state="readonly", width=18).pack(side=tk.LEFT)

        ttk.Label(top, text="Model:").pack(side=tk.LEFT, padx=(12, 6))
        ttk.Entry(top, textvariable=self.model_var, width=16).pack(side=tk.LEFT)

        ttk.Button(top, text="AI Rewrite Selection", command=self.rewrite_selection).pack(side=tk.RIGHT)

        row2 = ttk.Frame(self.root, padding=(8, 0, 8, 6))
        row2.pack(fill=tk.X)

        ttk.Label(row2, text="Document Type:").pack(side=tk.LEFT)
        ttk.Entry(row2, textvariable=self.document_type_var, width=24).pack(side=tk.LEFT, padx=(6, 14))

        ttk.Label(row2, text="Custom Instruction:").pack(side=tk.LEFT)
        ttk.Entry(row2, textvariable=self.custom_instruction_var).pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(6, 0))

        self.host_frame = ttk.Frame(self.root)
        self.host_frame.pack(fill=tk.BOTH, expand=True, padx=8, pady=8)
        self.host_frame.bind("<Configure>", self._resize_embedded_word)

        ttk.Label(self.root, textvariable=self.status_var, padding=(10, 0, 10, 8)).pack(fill=tk.X)

    def set_status(self, text: str):
        self.status_var.set(text)
        self.root.update_idletasks()

    def _ensure_word(self):
        if self.word is not None:
            return

        try:
            self.word = win32com.client.DispatchEx("Word.Application")
            self.word.Visible = True
            self.word.DisplayAlerts = False
        except Exception as exc:
            raise RuntimeError(f"Cannot start Microsoft Word: {exc}")

    def _embed_word_window(self):
        if not self.word or not self.word.ActiveWindow:
            return

        try:
            hwnd = int(self.word.ActiveWindow.Hwnd)
            self.word_hwnd = hwnd

            parent_hwnd = int(self.host_frame.winfo_id())
            ctypes.windll.user32.SetParent(hwnd, parent_hwnd)

            style = ctypes.windll.user32.GetWindowLongW(hwnd, GWL_STYLE)
            style = style | WS_CHILD | WS_VISIBLE
            style = style & ~WS_CAPTION & ~WS_THICKFRAME & ~WS_MINIMIZE & ~WS_MAXIMIZEBOX & ~WS_SYSMENU
            ctypes.windll.user32.SetWindowLongW(hwnd, GWL_STYLE, style)

            self._resize_embedded_word()
        except Exception as exc:
            raise RuntimeError(f"Cannot embed Word window: {exc}")

    def _resize_embedded_word(self, _event=None):
        if not self.word_hwnd:
            return
        try:
            width = max(100, self.host_frame.winfo_width())
            height = max(100, self.host_frame.winfo_height())
            ctypes.windll.user32.MoveWindow(self.word_hwnd, 0, 0, width, height, True)
        except Exception:
            pass

    def _track_selection(self):
        # Keep a snapshot of the last non-empty selection because clicking Tk buttons
        # can collapse Word's active selection.
        try:
            if self.word is not None and self.doc is not None:
                selection = self.word.Selection
                if selection is not None:
                    rng = selection.Range
                    text = _sanitize_selection_text(rng.Text)
                    if text.strip() and rng.Start < rng.End:
                        self.last_selection_start = int(rng.Start)
                        self.last_selection_end = int(rng.End)
                        self.last_selection_text = text
                        self.last_selection_doc = str(self.doc.FullName)
        except Exception:
            pass
        finally:
            self.root.after(250, self._track_selection)

    def open_docx(self):
        path = filedialog.askopenfilename(
            title="Open DOCX file",
            filetypes=[("Word Document", "*.docx")],
        )
        if not path:
            return

        try:
            self._ensure_word()
            if self.doc is not None:
                self.doc.Close(False)

            self.doc = self.word.Documents.Open(path)
            self.word.Activate()
            self.current_path = path
            self._embed_word_window()
            self.set_status(f"Opened: {path}")
        except Exception as exc:
            messagebox.showerror("Open Error", str(exc))
            self.set_status("Open failed")

    def save_docx(self):
        if self.doc is None:
            messagebox.showwarning("No Document", "Please open a DOCX first")
            return
        try:
            self.doc.Save()
            self.set_status("Saved")
        except Exception as exc:
            messagebox.showerror("Save Error", str(exc))

    def save_as_docx(self):
        if self.doc is None:
            messagebox.showwarning("No Document", "Please open a DOCX first")
            return

        path = filedialog.asksaveasfilename(
            title="Save DOCX As",
            defaultextension=".docx",
            filetypes=[("Word Document", "*.docx")],
        )
        if not path:
            return

        try:
            self.doc.SaveAs2(path)
            self.current_path = path
            self.set_status(f"Saved as: {path}")
        except Exception as exc:
            messagebox.showerror("Save As Error", str(exc))

    def rewrite_selection(self):
        try:
            if self.word is None or self.doc is None:
                raise RuntimeError("Please open a DOCX first")

            if self.doc.ReadOnly:
                raise RuntimeError("Document is read-only. Please disable read-only/protected mode before rewriting")

            selection = self.word.Selection
            if selection is None:
                raise RuntimeError("No active selection in Word")

            active_rng = selection.Range
            active_text = _sanitize_selection_text(active_rng.Text)

            using_cached = False
            if active_text.strip() and active_rng.Start < active_rng.End:
                rng = active_rng
                selected_text = active_text
            else:
                # Fallback to last captured selection if focus change collapsed current selection.
                if (
                    self.last_selection_start is None
                    or self.last_selection_end is None
                    or not self.last_selection_text.strip()
                    or self.last_selection_doc != str(self.doc.FullName)
                ):
                    raise RuntimeError(
                        "Selection not found. Highlight text in the embedded Word area first, then click Rewrite."
                    )

                rng = self.doc.Range(self.last_selection_start, self.last_selection_end)
                selected_text = _sanitize_selection_text(rng.Text)
                if not selected_text.strip():
                    raise RuntimeError(
                        "Last selection is no longer valid. Please highlight text again and retry."
                    )
                using_cached = True

            style_obj = rng.Style
            font_name = rng.Font.Name
            font_size = rng.Font.Size
            bold = rng.Font.Bold
            italic = rng.Font.Italic
            color = rng.Font.Color

            start_pos = rng.Start
            end_pos = rng.End
            context_start = max(0, start_pos - 350)
            context_end = min(self.doc.Content.End, end_pos + 350)
            context_before = self.doc.Range(context_start, start_pos).Text
            context_after = self.doc.Range(end_pos, context_end).Text

            user_prompt = _build_prompt(
                command=self.command_var.get().strip() or "Improve Writing",
                selected_text=selected_text,
                context_before=context_before,
                context_after=context_after,
                document_type=self.document_type_var.get().strip() or "เอกสารทั่วไป",
                user_custom_instruction=self.custom_instruction_var.get().strip(),
            )

            self.set_status("Calling AI...")
            client = _openai_compat_client()
            response = client.chat.completions.create(
                model=self.model_var.get().strip() or DEFAULT_MODEL,
                messages=[
                    {"role": "system", "content": SYSTEM_PROMPT},
                    {"role": "user", "content": user_prompt},
                ],
                temperature=0.3,
                top_p=0.8,
                max_tokens=1400,
            )

            new_text = (response.choices[0].message.content or "").strip()
            if not new_text:
                raise RuntimeError("Model returned empty text")

            rng.Text = new_text

            updated = self.doc.Range(start_pos, start_pos + len(new_text))
            updated.Style = style_obj
            updated.Font.Name = font_name
            updated.Font.Size = font_size
            updated.Font.Bold = bold
            updated.Font.Italic = italic
            updated.Font.Color = color

            self.last_selection_start = int(start_pos)
            self.last_selection_end = int(start_pos + len(new_text))
            self.last_selection_text = new_text
            self.last_selection_doc = str(self.doc.FullName)

            if using_cached:
                self.set_status("Rewrite completed (used last captured selection)")
            else:
                self.set_status("Rewrite completed")
        except Exception as exc:
            messagebox.showerror("Rewrite Error", str(exc))
            self.set_status("Rewrite failed")

    def on_close(self):
        try:
            if self.doc is not None:
                self.doc.Close(False)
        except Exception:
            pass

        try:
            if self.word is not None:
                self.word.Quit()
        except Exception:
            pass

        self.root.destroy()


def main():
    root = tk.Tk()
    EmbeddedWordEditor(root)
    root.mainloop()


if __name__ == "__main__":
    main()
