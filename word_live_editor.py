import os
import tkinter as tk
from tkinter import ttk, messagebox

import win32com.client
from openai import OpenAI

OPENAI_COMPAT_BASE_URL = os.getenv("OPENAI_BASE_URL", "http://127.0.0.1:11434/v1")
DEFAULT_MODEL = os.getenv("OPENAI_MODEL", "llama3.3")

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


def _client() -> OpenAI:
    api_key = os.getenv("OPENAI_API_KEY")
    if not api_key and OPENAI_COMPAT_BASE_URL.startswith(("http://127.0.0.1", "http://localhost")):
        api_key = "ollama"
    if not api_key:
        raise RuntimeError("OPENAI_API_KEY is required for non-local providers")
    return OpenAI(api_key=api_key, base_url=OPENAI_COMPAT_BASE_URL)


def _sanitize_word_selection_text(text: str) -> str:
    # Word selection often includes trailing paragraph/cell markers.
    return text.rstrip("\r\x07")


class WordLiveEditorApp:
    def __init__(self, root: tk.Tk):
        self.root = root
        self.root.title("Word Live AI Editor (Preserve Formatting)")
        self.root.geometry("740x460")

        self.command_var = tk.StringVar(value="Improve Writing")
        self.model_var = tk.StringVar(value=DEFAULT_MODEL)
        self.document_type_var = tk.StringVar(value="เอกสารทั่วไป")
        self.custom_instruction_var = tk.StringVar(value="")
        self.status_var = tk.StringVar(value="Ready")

        self._build_ui()

    def _build_ui(self):
        frame = ttk.Frame(self.root, padding=12)
        frame.pack(fill=tk.BOTH, expand=True)

        ttk.Label(frame, text="This app edits selected text in an already-open Microsoft Word document.").pack(anchor="w")
        ttk.Label(frame, text="1) Open Word + select text  2) Click Rewrite in this app").pack(anchor="w", pady=(0, 12))

        row1 = ttk.Frame(frame)
        row1.pack(fill=tk.X, pady=4)
        ttk.Label(row1, text="Command", width=14).pack(side=tk.LEFT)
        ttk.Combobox(row1, textvariable=self.command_var, values=COMMANDS, state="readonly", width=24).pack(side=tk.LEFT)

        row2 = ttk.Frame(frame)
        row2.pack(fill=tk.X, pady=4)
        ttk.Label(row2, text="Model", width=14).pack(side=tk.LEFT)
        ttk.Entry(row2, textvariable=self.model_var, width=26).pack(side=tk.LEFT)

        row3 = ttk.Frame(frame)
        row3.pack(fill=tk.X, pady=4)
        ttk.Label(row3, text="Document Type", width=14).pack(side=tk.LEFT)
        ttk.Entry(row3, textvariable=self.document_type_var, width=50).pack(side=tk.LEFT, fill=tk.X, expand=True)

        row4 = ttk.Frame(frame)
        row4.pack(fill=tk.X, pady=4)
        ttk.Label(row4, text="Custom Instruction", width=14).pack(side=tk.LEFT)
        ttk.Entry(row4, textvariable=self.custom_instruction_var, width=50).pack(side=tk.LEFT, fill=tk.X, expand=True)

        box = ttk.LabelFrame(frame, text="Preview")
        box.pack(fill=tk.BOTH, expand=True, pady=(12, 8))

        self.preview = tk.Text(box, wrap=tk.WORD, height=13, font=("Segoe UI", 10))
        self.preview.pack(fill=tk.BOTH, expand=True, padx=8, pady=8)
        self.preview.insert("1.0", "Click 'Load Current Selection' to preview selected text from Word.")

        buttons = ttk.Frame(frame)
        buttons.pack(fill=tk.X)
        ttk.Button(buttons, text="Load Current Selection", command=self.load_selection_preview).pack(side=tk.LEFT)
        ttk.Button(buttons, text="Rewrite Selected Text In Word", command=self.rewrite_selection_in_word).pack(side=tk.RIGHT)

        ttk.Label(frame, textvariable=self.status_var).pack(anchor="w", pady=(8, 0))

    def _get_word_objects(self):
        try:
            word = win32com.client.GetObject(Class="Word.Application")
        except Exception:
            word = win32com.client.Dispatch("Word.Application")

        if word is None:
            raise RuntimeError("Cannot connect to Microsoft Word")

        if word.Documents.Count == 0:
            raise RuntimeError("No open document in Microsoft Word")

        selection = word.Selection
        if selection is None:
            raise RuntimeError("No active selection in Microsoft Word")

        return word, selection

    def load_selection_preview(self):
        try:
            _, selection = self._get_word_objects()
            text = _sanitize_word_selection_text(selection.Range.Text)
            if not text.strip():
                raise RuntimeError("Please select text in Word first")

            self.preview.delete("1.0", tk.END)
            self.preview.insert("1.0", text)
            self.status_var.set("Selection loaded from Word")
        except Exception as exc:
            messagebox.showerror("Word Error", str(exc))
            self.status_var.set("Load failed")

    def rewrite_selection_in_word(self):
        try:
            word, selection = self._get_word_objects()
            rng = selection.Range

            selected_text = _sanitize_word_selection_text(rng.Text)
            if not selected_text.strip():
                raise RuntimeError("Please select non-empty text in Word first")

            # Keep the existing style/font footprint from the first character.
            style_obj = rng.Style
            font_name = rng.Font.Name
            font_size = rng.Font.Size
            bold = rng.Font.Bold
            italic = rng.Font.Italic
            color = rng.Font.Color

            doc = word.ActiveDocument
            start_pos = rng.Start
            end_pos = rng.End

            context_start = max(0, start_pos - 300)
            context_end = min(doc.Content.End, end_pos + 300)

            before_rng = doc.Range(context_start, start_pos)
            after_rng = doc.Range(end_pos, context_end)
            context_before = before_rng.Text
            context_after = after_rng.Text

            user_prompt = _build_prompt(
                command=self.command_var.get().strip() or "Improve Writing",
                selected_text=selected_text,
                context_before=context_before,
                context_after=context_after,
                document_type=self.document_type_var.get().strip() or "เอกสารทั่วไป",
                user_custom_instruction=self.custom_instruction_var.get().strip(),
            )

            self.status_var.set("Calling AI...")
            self.root.update_idletasks()

            client = _client()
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

            # Re-apply style metadata to the replaced range for visual consistency.
            updated_rng = doc.Range(start_pos, start_pos + len(new_text))
            updated_rng.Style = style_obj
            updated_rng.Font.Name = font_name
            updated_rng.Font.Size = font_size
            updated_rng.Font.Bold = bold
            updated_rng.Font.Italic = italic
            updated_rng.Font.Color = color

            self.preview.delete("1.0", tk.END)
            self.preview.insert("1.0", new_text)
            self.status_var.set("Rewrite completed in Microsoft Word")
        except Exception as exc:
            messagebox.showerror("Rewrite Error", str(exc))
            self.status_var.set("Rewrite failed")


def main():
    root = tk.Tk()
    WordLiveEditorApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
