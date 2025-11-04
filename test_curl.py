import requests

API_URL = "https://router.huggingface.co/hf-inference/models/deepseek-ai/DeepSeek-OCR"
headers = {"Authorization": "Bearer YOUR_HUGGINGFACE_TOKEN", "Content-Type": "application/json"}

payload = {
    "inputs": {
        "prompt": "<image>\n<|grounding|>Convert the document to markdown.",
        "image": "data:image/jpeg;base64,/9j/4AAQSkZJRgABAQAAAQABAAD/2wBDAAYEBQYFBAYGBQYHBwYIChAKCgkJChQODwwQFxQYGBcUFhYaHSUfGhsjHBYWICwgIyYnKSopGR8tMC0oMCUoKSj/2wBDAQcHBwoIChMKChMoGhYaKCgoKCgoKCgoKCgoKCgoKCgoKCgoKCgoKCgoKCgoKCgoKCgoKCgoKCgoKCgoKCgoKCj/wAARCAABAAEDASIAAhEBAxEB/8QAFQABAQAAAAAAAAAAAAAAAAAAAAv/xAAUEAEAAAAAAAAAAAAAAAAAAAAA/8QAFQEBAQAAAAAAAAAAAAAAAAAAAAX/xAAUEQEAAAAAAAAAAAAAAAAAAAAA/9oADAMBAAIRAxEAPwCdABmX/9k="
    }
}

response = requests.post(API_URL, headers=headers, json=payload)
print("Status Code:", response.status_code)
print("Response:", response.text)
