import requests

try:
    r = requests.get('https://api.puter.com/v1/ai/chat', timeout=10)
    print(f"Status: {r.status_code}")
except requests.exceptions.Timeout:
    print("Timeout")
except requests.exceptions.ConnectionError:
    print("ConnectionError")
except Exception as e:
    print(f"Other error: {type(e).__name__}")
