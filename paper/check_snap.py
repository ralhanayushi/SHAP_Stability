import json
import os

html_path = r"c:\Users\bhumi w\OneDrive\Desktop\shap\shap_churn_stability\frontend\index.html"
with open(html_path, "r", encoding="utf-8") as f:
    text = f.read()

idx1 = text.find('<script id="snap"')
idx2 = text.find('</script>', idx1)
start = text.find('>', idx1) + 1
raw = text[start:idx2].strip()

data = json.loads(raw)
print("Keys in dashboard snapshot JSON:", list(data.keys()))
for k in data:
    if isinstance(data[k], list):
        print(f"  {k}: list of {len(data[k])} items")
        if k in ['audit', 'test', 'stab', 'sub']:
            print("   sample:", json.dumps(data[k][:2], indent=4))
    elif isinstance(data[k], dict):
        print(f"  {k}: dict with keys {list(data[k].keys())[:5]}")
        if k in ['rec', 'conf']:
            print("   sample:", json.dumps(data[k], indent=4))
