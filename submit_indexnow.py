"""Submit tool site URL to IndexNow (Bing/Yandex/Seznam/Naver)."""
import json
import urllib.request

KEY = "df9e6c706bd569f0bb86c041accccaf0"
TOOL = "https://18182119-qq.github.io/elec-calc-tool"

payload = {
    "host": "18182119-qq.github.io",
    "key": KEY,
    "keyLocation": TOOL + "/" + KEY + ".txt",
    "urlList": [TOOL + "/"],
}
req = urllib.request.Request(
    "https://api.indexnow.org/IndexNow",
    data=json.dumps(payload).encode("utf-8"),
    headers={"Content-Type": "application/json; charset=utf-8"},
)
with urllib.request.urlopen(req, timeout=30) as r:
    print("IndexNow status:", r.status)
