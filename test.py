import requests
import json

# Sample payload
payload = {
    "model_config": {
        "model": "llama3.3",
        "system_instruction": "System prompt here",
        "temperature": 0.3,
        "top_p": 0.8
    },
    "data_payload": {
        "command": "Improve Writing",
        "selected_text": "นี่คือข้อความที่ต้องการปรับปรุง",
        "context_before": "บริบทก่อนหน้า",
        "context_after": "บริบทถัดไป",
        "document_type": "เอกสารทั่วไป",
        "user_custom_instruction": ""
    }
}

# Send request to the server
response = requests.post('http://localhost:5000/edit', json=payload)

if response.status_code == 200:
    result = response.json()
    print("New Text:", result.get('new_text'))
else:
    print("Error:", response.text)
