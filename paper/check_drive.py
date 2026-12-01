import urllib.request
import re
import sys

url = 'https://drive.google.com/drive/folders/1LnEvfZJIjKEM8UEZfJXVtw0skQzUaCMw'
req = urllib.request.Request(url, headers={'User-Agent': 'Mozilla/5.0'})
try:
    with urllib.request.urlopen(req) as resp:
        html = resp.read().decode('utf-8', errors='ignore')
        matches = set(re.findall(r'[\w\-\.\s\(\)]+\.(?:pdf|docx|txt|csv|xlsx|pptx|png|jpg|jpeg|html|json)', html))
        for m in sorted(matches):
            if not m.startswith('logo_') and not m.startswith('drive_') and not m.startswith('broken_'):
                print("Drive file:", m)
except Exception as e:
    print("Error:", e)
