import os
import tkinter as tk
from tkinter import filedialog, messagebox
from tkinter import ttk

from docx import Document
from openai import OpenAI

OPENAI_COMPAT_BASE_URL = os.getenv("OPENAI_BASE_URL", "http://127.0.0.1:11434/v1")
DEFAULT_MODEL = os.getenv("OPENAI_MODEL", "llama3.3")

SYSTEM_PROMPT = """
คุณคือ Professional AI Document Editor ผู้เชี่ยวชาญการปรับปรุงเอกสารภาษาไทย

กติกาผลลัพธ์:
- ถ้าเป็นคำสั่งแก้ไข/เขียนใหม่ ให้ตอบกลับเฉพาะข้อความใหม่ พร้อมใช้งานทันที
- ไม่ต้องมีคำเกริ่นหรือบทสนทนาเกินจำเป็น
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


class DocxEditorApp:
    def __init__(self, root: tk.Tk):
        self.root = root
        self.root.title("Word AI DOCX Editor")
        self.root.geometry("1120x760")

        self.current_file = None
        self.model_name = DEFAULT_MODEL

        self._build_ui()

    def _build_ui(self):
        top = ttk.Frame(self.root, padding=10)
        top.pack(fill=tk.X)

        ttk.Button(top, text="Open DOCX", command=self.open_docx).pack(side=tk.LEFT)
        ttk.Button(top, text="Save", command=self.save_docx).pack(side=tk.LEFT, padx=(8, 0))
        ttk.Button(top, text="Save As", command=self.save_as_docx).pack(side=tk.LEFT, padx=(8, 0))

        ttk.Label(top, text="Command:").pack(side=tk.LEFT, padx=(20, 6))
        self.command_var = tk.StringVar(value="Improve Writing")
        self.command_combo = ttk.Combobox(top, textvariable=self.command_var, values=COMMANDS, state="readonly", width=20)
        self.command_combo.pack(side=tk.LEFT)

        ttk.Label(top, text="Model:").pack(side=tk.LEFT, padx=(16, 6))
        self.model_var = tk.StringVar(value=DEFAULT_MODEL)
        ttk.Entry(top, textvariable=self.model_var, width=18).pack(side=tk.LEFT)

        ttk.Button(top, text="AI Rewrite Selection", command=self.ai_rewrite_selection).pack(side=tk.RIGHT)

        self.status_var = tk.StringVar(value="Ready")
        ttk.Label(self.root, textvariable=self.status_var, padding=(12, 4)).pack(fill=tk.X)

        self.text = tk.Text(self.root, wrap=tk.WORD, undo=True, font=("Segoe UI", 11))
        self.text.pack(fill=tk.BOTH, expand=True, padx=10, pady=(0, 10))

    def set_status(self, message: str):
        self.status_var.set(message)
        self.root.update_idletasks()

    def open_docx(self):
        path = filedialog.askopenfilename(
            title="Open DOCX file",
            filetypes=[("Word Document", "*.docx")],
        )
        if not path:
            return

        try:
            doc = Document(path)
            paragraphs = [p.text for p in doc.paragraphs]
            content = "\n".join(paragraphs)

            self.text.delete("1.0", tk.END)
            self.text.insert("1.0", content)

            self.current_file = path
            self.set_status(f"Opened: {path}")
        except Exception as exc:
            messagebox.showerror("Open Error", str(exc))

    def _write_docx(self, path: str):
        content = self.text.get("1.0", tk.END).rstrip("\n")
        lines = content.split("\n")

        doc = Document()
        if not lines:
            doc.add_paragraph("")
        else:
            for line in lines:
                doc.add_paragraph(line)
        doc.save(path)

    def save_docx(self):
        if not self.current_file:
            self.save_as_docx()
            return
        try:
            self._write_docx(self.current_file)
            self.set_status(f"Saved: {self.current_file}")
        except Exception as exc:
            messagebox.showerror("Save Error", str(exc))

    def save_as_docx(self):
        path = filedialog.asksaveasfilename(
            title="Save DOCX file",
            defaultextension=".docx",
            filetypes=[("Word Document", "*.docx")],
        )
        if not path:
            return
        try:
            self._write_docx(path)
            self.current_file = path
            self.set_status(f"Saved: {path}")
        except Exception as exc:
            messagebox.showerror("Save Error", str(exc))

    def _get_client(self) -> OpenAI:
        api_key = os.getenv("OPENAI_API_KEY")
        if not api_key and OPENAI_COMPAT_BASE_URL.startswith(("http://127.0.0.1", "http://localhost")):
            api_key = "ollama"
        if not api_key:
            raise RuntimeError("OPENAI_API_KEY is required for non-local providers")
        return OpenAI(api_key=api_key, base_url=OPENAI_COMPAT_BASE_URL)

    def ai_rewrite_selection(self):
        try:
            selected_text = self.text.get(tk.SEL_FIRST, tk.SEL_LAST)
            start_index = self.text.index(tk.SEL_FIRST)
            end_index = self.text.index(tk.SEL_LAST)
        except tk.TclError:
            messagebox.showwarning("No Selection", "Please select text to rewrite.")
            return

        selected_text = selected_text.strip()
        if not selected_text:
            messagebox.showwarning("No Selection", "Please select non-empty text.")
            return

        full_text = self.text.get("1.0", tk.END)
        start_char = int(self.text.count("1.0", start_index, "chars")[0])
        end_char = int(self.text.count("1.0", end_index, "chars")[0])

        context_before = full_text[max(0, start_char - 300):start_char]
        context_after = full_text[end_char:min(len(full_text), end_char + 300)]

        command = self.command_var.get().strip() or "Improve Writing"
        model_name = self.model_var.get().strip() or DEFAULT_MODEL

        user_prompt = (
            f"คำสั่ง: {command}\n\n"
            f"ข้อความที่เลือก: {selected_text}\n\n"
            f"บริบทก่อนหน้า: {context_before}\n\n"
            f"บริบทถัดไป: {context_after}\n\n"
            f"ประเภทเอกสาร: เอกสารทั่วไป"
        )

        self.set_status("Sending request to AI...")

        try:
            client = self._get_client()
            response = client.chat.completions.create(
                model=model_name,
                messages=[
                    {"role": "system", "content": SYSTEM_PROMPT},
                    {"role": "user", "content": user_prompt},
                ],
                temperature=0.3,
                top_p=0.8,
                max_tokens=1200,
            )
            new_text = (response.choices[0].message.content or "").strip()
            if not new_text:
                raise RuntimeError("Model returned empty text")

            self.text.delete(start_index, end_index)
            self.text.insert(start_index, new_text)
            self.set_status("Rewrite complete")
        except Exception as exc:
            messagebox.showerror("AI Error", str(exc))
            self.set_status("Rewrite failed")


def main():
    root = tk.Tk()
    app = DocxEditorApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
