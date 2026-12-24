"""驗收第 2、6 項：先啟動伺服器（dotnet run --project src/Server），再執行本檔。不碰 Office。"""
import base64, io, json, os, re, sys, urllib.request, urllib.error, zipfile
from concurrent.futures import ThreadPoolExecutor

sys.stdout.reconfigure(encoding="utf-8")
BASE = sys.argv[1] if len(sys.argv) > 1 else "http://localhost:5080"
failed = []

def check(name, ok):
    print(("PASS " if ok else "FAIL ") + name)
    if not ok:
        failed.append(name)

def token():
    page = urllib.request.urlopen(BASE + "/").read().decode()
    return re.search(r"mailhelper://open\?t=([0-9a-f]{32})", page).group(1)

def redeem(t):
    try:
        with urllib.request.urlopen(urllib.request.Request(f"{BASE}/api/tickets/{t}/redeem", method="POST")) as r:
            return r.status, json.load(r)
    except urllib.error.HTTPError as e:
        return e.code, None

t = token()
status, data = redeem(t)
check("第一次換取回 200", status == 200)
for key in ("to", "cc", "bcc", "subject", "docx"):
    check(f"回應含 {key}", bool(data.get(key)))
print("  subject =", data["subject"])
check("同一代碼第二次回 410", redeem(t)[0] == 410)
check("不存在的代碼回 410", redeem("0" * 32)[0] == 410)
t = token()
with ThreadPoolExecutor(8) as pool:
    codes = [s for s, _ in pool.map(redeem, [t] * 8)]
check(f"同一代碼並行 8 次只有 1 次成功 {codes}", codes.count(200) == 1 and codes.count(410) == 7)

docx = base64.b64decode(data["docx"])
os.makedirs("docs/evidence", exist_ok=True)
open("docs/evidence/filled.docx", "wb").write(docx)
xml = zipfile.ZipFile(io.BytesIO(docx)).read("word/document.xml").decode()
text = "".join(re.findall(r"<w:t(?: [^>]*)?>([^<]*)</w:t>", xml))
check("記號全部取代（含跨 run 的 [Y001]）", not re.search(r"\[(Y\d{3}|Table\d{2})\]", text))
check("資料表為 1 列表頭 + 3 列資料", len(re.findall(r"<w:tr[ >]", xml)) == 4)
check("三筆資料都在", all(x in text for x in ("P-001", "P-002", "P-003")))
check("日期已填入", bool(re.search(r"預計於 \d{4}年\d{2}月\d{2}日", text)))

print("結果：", "全部通過" if not failed else f"{len(failed)} 項失敗")
sys.exit(1 if failed else 0)
