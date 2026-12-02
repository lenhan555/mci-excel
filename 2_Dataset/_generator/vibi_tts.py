"""Tạo giọng đọc qua vibi.pro (API kiểu ElevenLabs, bất đồng bộ).

Dùng: python vibi_tts.py <file_lời_đọc.txt> <ra.mp3> [voice_id] [model_id] [speed]
Key lấy từ biến môi trường VIBI_API_KEY, không ghi vào file.
Mặc định giọng Tuyết (miền Nam), model eleven_flash_v2_5 (eleven_multilingual_v2 không nhận tiếng Việt).
"""
import json, os, sys, time, urllib.request

BASE = "https://api.vibi.pro"
KEY = os.environ["VIBI_API_KEY"]


def call(method, path, body=None):
    req = urllib.request.Request(BASE + path, method=method, headers={"xi-api-key": KEY, "Content-Type": "application/json", "User-Agent": "curl/8.0"},
                                 data=json.dumps(body).encode("utf-8") if body else None)
    with urllib.request.urlopen(req, timeout=120) as r:
        return json.loads(r.read().decode("utf-8"))


def tts(text, out, voice="xjyQliDr4k3i3iSr1wSb", model="eleven_flash_v2_5", speed=1.0):
    job = call("POST", f"/v1/text-to-speech/{voice}", dict(
        text=text, model_id=model, language_code="vi",
        voice_settings=dict(stability=0.5, similarity_boost=0.75, speed=speed)))
    for _ in range(90):
        h = call("GET", f"/v1/history/{job['id']}")
        if h["status"] == "completed":
            open(out, "wb").write(urllib.request.urlopen(urllib.request.Request(h["result"]["audio_url"], headers={"User-Agent": "curl/8.0"}), timeout=120).read())
            return h["credits_deducted"]
        if h["status"] in ("failed", "error"):
            raise RuntimeError(h.get("detail_error") or h.get("error"))
        time.sleep(2)
    raise TimeoutError(job["id"])


if __name__ == "__main__":
    src, out = sys.argv[1], sys.argv[2]
    a = sys.argv[3:]
    c = tts(open(src, encoding="utf-8").read().strip(), out, *(a[:2] + [float(a[2])] if len(a) > 2 else a))
    print("ok", out, "credits", c)
