import requests
from PIL import Image
import base64
import io

# === CONFIGURACIÓN ===
API_URL = "https://router.huggingface.co/hf-inference/models/deepseek-ai/DeepSeek-OCR"
headers = {"Authorization": "Bearer YOUR_HUGGINGFACE_TOKEN", "Content-Type": "application/json"}

# === CARGA IMAGEN ===
image_path = "test_image.jpg"  # coloca el nombre de tu imagen
with open(image_path, "rb") as f:
    img_bytes = f.read()
img_base64 = base64.b64encode(img_bytes).decode("utf-8")

# === PROMPT (instrucción) ===
payload = {
    "inputs": {
        "prompt": "<image>\n<|grounding|>Convert the document to markdown.",
        "image": img_base64
    }
}

# === PETICIÓN A LA API ===
response = requests.post(API_URL, headers=headers, json=payload)

# === RESULTADO ===
if response.status_code == 200:
    result = response.json()
    print("\n🧠 Resultado OCR:\n")
    print(result)
else:
    print("⚠️ Error:", response.status_code, response.text)
