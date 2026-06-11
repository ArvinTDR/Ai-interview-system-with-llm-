import requests

response = requests.post(
    "http://localhost:11434/api/generate",
    json={
        "model": "llama3",
        "prompt": "Generate 3 interview questions for a Python developer",
        "stream": False
    }
)

print(response.json()["response"])
