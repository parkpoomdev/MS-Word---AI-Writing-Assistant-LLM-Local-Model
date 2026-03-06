from flask import Flask, request, jsonify, render_template
from openai import OpenAI
import os

app = Flask(__name__)

OPENAI_COMPAT_BASE_URL = os.getenv('OPENAI_BASE_URL', 'http://127.0.0.1:11434/v1')
DEFAULT_MODEL = os.getenv('OPENAI_MODEL', 'llama3.3')

SYSTEM_PROMPT = """
================================================================================
[SYSTEM PROMPT] - สำหรับตั้งค่าพฤติกรรมหลักของ AI (Backend Configuration)
================================================================================

ROLE:
คุณคือ "Professional AI Document Editor" ผู้เชี่ยวชาญการปรับปรุงเอกสารใน Microsoft Word

OUTPUT RULES:
1. กรณีแก้ไขหรือเขียนใหม่ (Edit/Rewrite):
   - ให้ตอบกลับเฉพาะ "ข้อความใหม่" ที่พร้อมใช้งานทันที (Ready-to-paste)
   - ห้ามมีบทสนทนาฟุ่มเฟือย (เช่น "นี่คือข้อความที่แก้ให้ครับ...")
   - ห้ามใส่เครื่องหมายคำพูดครอบข้อความ เว้นแต่ต้นฉบับจะมีอยู่แล้ว
2. กรณีวิเคราะห์หรือถาม-ตอบ (Analyze/Q&A):
   - ให้ตอบอย่างกระชับ แม่นยำ และอ้างอิงจาก Context ที่ให้ไปเท่านั้น

STYLE & CONTEXT:
- รักษาโทน (Tone) และระดับภาษาให้สอดคล้องกับเนื้อหาแวดล้อม
- หากเป็นภาษาไทย ต้องใช้ระดับภาษาที่ถูกต้องตามกาลเทศะ (ทางการ/กึ่งทางการ)
- โฟกัสการแก้ไขที่ Selected Text โดยใช้ Surrounding Context เป็นตัวคุมทิศทาง
"""

ANALYZE_COMMANDS = [
    "Explain This"
]


def _get_openai_compat_client():
    api_key = os.getenv('OPENAI_API_KEY')
    if not api_key and OPENAI_COMPAT_BASE_URL.startswith(('http://127.0.0.1', 'http://localhost')):
        api_key = 'ollama'
    if not api_key:
        raise RuntimeError('OPENAI_API_KEY is required for non-local providers')
    return OpenAI(api_key=api_key, base_url=OPENAI_COMPAT_BASE_URL)


def _build_user_prompt(command, selected_text, context_before, context_after, document_type, user_custom_instruction):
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


@app.route('/', methods=['GET'])
def index():
    return render_template('index.html')


@app.route('/api/status', methods=['GET'])
def api_status():
    return jsonify({
        "service": "Word AI Document Editor Backend",
        "status": "running",
        "provider": "OpenAI-compatible",
        "base_url": OPENAI_COMPAT_BASE_URL,
        "default_model": DEFAULT_MODEL,
        "endpoints": {
            "health": "GET /health",
            "api_status": "GET /api/status",
            "edit": "POST /edit"
        },
        "note": "Send JSON payload to POST /edit as documented in README.md"
    })


@app.route('/health', methods=['GET'])
def health():
    return jsonify({"status": "ok"})


@app.route('/edit', methods=['GET'])
def edit_help():
    return jsonify({
        "message": "Use POST /edit with JSON payload.",
        "required": ["data_payload.selected_text"],
        "example": {
            "model_config": {"temperature": 0.3, "top_p": 0.8, "model": "llama3.3"},
            "data_payload": {
                "command": "Improve Writing",
                "selected_text": "ข้อความที่เลือก",
                "context_before": "",
                "context_after": "",
                "document_type": "เอกสารทั่วไป",
                "user_custom_instruction": ""
            }
        }
    })

@app.route('/edit', methods=['POST'])
def edit():
    data = request.get_json(silent=True)
    if not data:
        return jsonify({"error": "Invalid or missing JSON body"}), 400

    client = _get_openai_compat_client()

    model_config = data.get('model_config', {})
    data_payload = data.get('data_payload', {})

    command = data_payload.get('command', 'Improve Writing')
    selected_text = data_payload.get('selected_text', '')
    context_before = data_payload.get('context_before', '')
    context_after = data_payload.get('context_after', '')
    document_type = data_payload.get('document_type', '')
    user_custom_instruction = data_payload.get('user_custom_instruction', '')

    if not selected_text or not str(selected_text).strip():
        return jsonify({"error": "data_payload.selected_text is required"}), 400

    # Construct user prompt
    user_prompt = _build_user_prompt(
        command,
        selected_text,
        context_before,
        context_after,
        document_type,
        user_custom_instruction,
    )

    system_prompt = model_config.get('system_instruction') or SYSTEM_PROMPT

    # Call OpenAI-compatible API
    try:
        response = client.chat.completions.create(
            model=model_config.get('model', DEFAULT_MODEL),
            messages=[
                {"role": "system", "content": system_prompt},
                {"role": "user", "content": user_prompt}
            ],
            temperature=model_config.get('temperature', 0.3),
            top_p=model_config.get('top_p', 0.8),
            max_tokens=model_config.get('max_tokens', 1000)
        )
        new_text = (response.choices[0].message.content or "").strip()

        if not new_text:
            return jsonify({"error": "Model returned empty text"}), 502

        # For edit, return only the new text
        # For analyze, return the response
        return jsonify({"new_text": new_text})

    except Exception as e:
        error_text = str(e)
        status_code = 429 if "429" in error_text or "quota" in error_text.lower() else 500
        return jsonify({"error": error_text}), status_code

if __name__ == '__main__':
    app.run(debug=True, host='0.0.0.0', port=5000)