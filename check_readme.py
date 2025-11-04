import requests

response = requests.get('https://huggingface.co/deepseek-ai/DeepSeek-OCR/resolve/main/README.md')
content = response.text
lines = content.split('\n')
for i, line in enumerate(lines):
    if 'Inference' in line or 'API' in line or 'router' in line.lower() or 'hf-inference' in line.lower() or 'vLLM' in line or 'Hugging Face' in line or 'Space' in line or 'demo' in line.lower() or 'https://' in line or 'space' in line.lower() or 'huggingface.co/spaces' in line.lower() or 'Try it out' in line or 'spaces' in line.lower() or 'Try out' in line or 'Try' in line or 'Demo' in line or 'space' in line or 'Recipes' in line or 'recipes' in line.lower() or 'DeepSeek' in line:
        print(f'Line {i}: {line}')
