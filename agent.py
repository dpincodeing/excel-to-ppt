import json
import urllib.request

from metrics import METRICS

def ask_model(prompt):
    body = json.dumps({
        "model": "qwen3.5:9b",
        "messages": [{"role": "user", "content": prompt}],
        "stream": False,
        "think": False,
        "format": "json",
    }).encode()
    request = urllib.request.Request(
        "http://localhost:11434/api/chat", data=body,
        headers={"Content-Type": "application/json"})
    with urllib.request.urlopen(request, timeout=180) as response:
        reply = json.load(response)
    return json.loads(reply["message"]["content"])

def choose_metric(question):
    answer = ask_model(
        f"Question: {question}\nPick one metric from {list(METRICS)}. "
        'Reply as JSON: {"metric": "name"}. If none fits, use "none".')
    name = answer.get("metric")
    if name not in METRICS:
        raise ValueError("I can only answer about revenue or orders by region")
    return name

def write_title(metric, rows):
    top = rows[0][0]
    fallback = f"{top} has the highest {metric.split('_')[0]}"
    if len(rows) > 1 and rows[0][1] == rows[1][1]:
        return f"{metric.split('_')[0].title()} by region"
    try:
        answer = ask_model(
            f"Metric: {metric}. Results, highest first: {rows}. "
            "Write a slide title under 10 words, with no digits. "
            'Reply as JSON: {"title": "text"}.')
        title = str(answer.get("title", "")).strip()
    except (OSError, ValueError):
        return fallback
    valid = top in title and len(title.split()) <= 10 and not any(c.isdigit() for c in title)
    return title if valid else fallback