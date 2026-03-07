# MS Word AI Writing Assistant (Local LLM)

![Application Thumbnail](ApplicationThumbnail.png)

Thai + English installation guide for running this project with local LLMs (Ollama/OpenAI-compatible endpoint).

## English

### 1) Prerequisites

1. Windows with Microsoft Word installed (for Word-integrated tools).
2. Python 3.10+.
3. Ollama installed and running.

### 2) Install Python dependencies

```powershell
pip install -r requirements.txt
```

### 3) Prepare local model (Ollama)

```powershell
ollama serve
ollama pull gemma3:4b
```

You can replace `gemma3:4b` with any model you want (for example `llama3.3`).

### 4) Set environment variables

PowerShell:

```powershell
$env:OPENAI_BASE_URL='http://127.0.0.1:11434/v1'
$env:OPENAI_MODEL='gemma3:4b'
```

Local provider note:
- API key is optional for local endpoints (`localhost` / `127.0.0.1`).
- For remote providers, set `OPENAI_API_KEY`.

### 5) Run applications

Backend API + browser test UI:

```powershell
python app.py
```

Open `http://127.0.0.1:5000/`.

Desktop DOCX editor:

```powershell
python docx_editor_app.py
```

Microsoft Word live editor:

```powershell
python word_live_editor.py
```

Embedded Word editor:

```powershell
python word_embedded_editor.py
```

Professional floating toolbar:

```powershell
python word_toolbar.py
```

### 6) Features in `word_toolbar.py`

- Multi-format generation in one request.
- Result panel with 2 modes:
  `Compare each all result` and `Compare result with original`.
- Per-result tabs: `Result 1..N`.
- Side-by-side original vs recommended comparison columns.
- Compare-before-apply diff popup (Original vs Edited).
- Apply options from config (no popup ask):
  - Highlight on/off and highlight color
  - Replace only (disable highlight)
  - Merge formatting with source on/off
- Result font controls (system Font + Size) with persistent settings.
- `Restore default` for result font formatting.
- Text normalization for better wrapping and fewer empty-line artifacts.

---

## ภาษาไทย

### 1) สิ่งที่ต้องมี

1. Windows และติดตั้ง Microsoft Word (สำหรับโหมดที่ทำงานร่วมกับ Word)
2. Python 3.10 ขึ้นไป
3. ติดตั้ง Ollama และเปิดใช้งานอยู่

### 2) ติดตั้ง dependencies ของ Python

```powershell
pip install -r requirements.txt
```

### 3) เตรียมโมเดล local (Ollama)

```powershell
ollama serve
ollama pull gemma3:4b
```

สามารถเปลี่ยน `gemma3:4b` เป็นโมเดลอื่นได้ เช่น `llama3.3`

### 4) ตั้งค่า environment variables

PowerShell:

```powershell
$env:OPENAI_BASE_URL='http://127.0.0.1:11434/v1'
$env:OPENAI_MODEL='gemma3:4b'
```

หมายเหตุ:
- ถ้าใช้ local endpoint (`localhost` / `127.0.0.1`) ไม่จำเป็นต้องใส่ API key
- ถ้าใช้ provider ภายนอก ต้องกำหนด `OPENAI_API_KEY`

### 5) วิธีรันโปรแกรม

รัน Backend API + หน้าเว็บทดสอบ:

```powershell
python app.py
```

เปิด `http://127.0.0.1:5000/`

โปรแกรมแก้ไข DOCX แบบ desktop:

```powershell
python docx_editor_app.py
```

โปรแกรมแก้ไขบน Word โดยตรง:

```powershell
python word_live_editor.py
```

โปรแกรม Word แบบฝังในหน้าต่างแอป:

```powershell
python word_embedded_editor.py
```

Toolbar แบบลอยสำหรับใช้งานกับ Word:

```powershell
python word_toolbar.py
```

### 6) ฟีเจอร์เพิ่มใน `word_toolbar.py`

- สร้างหลายรูปแบบผลลัพธ์จากคำขอเดียว
- แผง Result มี 2 โหมด:
  `Compare each all result` และ `Compare result with original`
- มีแท็บผลลัพธ์แยก `Result 1..N`
- เปรียบเทียบแบบ 2 คอลัมน์ Original กับ Recommended result
- มีหน้าต่างเปรียบเทียบ Original vs Edited ก่อน Apply
- ตั้งค่าการ Apply ล่วงหน้าได้ (ไม่ถามซ้ำทุกครั้ง):
  - เปิด/ปิดไฮไลต์ และเลือกสีไฮไลต์
  - Replace อย่างเดียว (ปิดไฮไลต์)
  - เปิด/ปิด Merge formatting with source
- เลือกฟอนต์ระบบและขนาดในหน้า Result และจำค่าครั้งล่าสุด
- มีปุ่ม `Restore default` สำหรับค่าฟอนต์
- มีการ normalize ข้อความเพื่อลดบรรทัดว่างแฝง และช่วยการ wrap ให้อ่านง่ายขึ้น

---

## API Endpoints

- `GET /api/status`
- `GET /health`
- `POST /edit`

Example payload:

```json
{
  "model_config": {
    "system_instruction": "...",
    "temperature": 0.3,
    "top_p": 0.8
  },
  "data_payload": {
    "command": "Improve Writing",
    "selected_text": "Your selected text here",
    "context_before": "Context before",
    "context_after": "Context after",
    "document_type": "Report",
    "user_custom_instruction": ""
  }
}
```
