"""Tạo lại data.json từ file Excel đơn vị hành chính.
Cách dùng:  python update_data.py DonViHanhChinh2026.xlsx data.json
Cần cài:    pip install openpyxl
"""
import sys, json
from openpyxl import load_workbook

src = sys.argv[1] if len(sys.argv) > 1 else "DonViHanhChinh2026.xlsx"
dst = sys.argv[2] if len(sys.argv) > 2 else "data.json"
wb = load_workbook(src, read_only=True)
names = {}
for r in wb["00"].iter_rows(min_row=4, values_only=True):   # sheet tổng hợp: cột A = mã tỉnh, B = tên tỉnh
    if r[0] and r[1]:
        names[str(r[0]).strip().zfill(2)] = r[1]
out = []
for ws in wb.worksheets:
    if ws.title == "00":
        continue
    code = ws.title[:2]
    p = {"c": code, "n": names.get(code, ws.title[3:]), "w": []}
    cur = None
    for row in ws.iter_rows(min_row=2, max_col=5, values_only=True):
        a, b, _, d, e = (list(row) + [None] * 5)[:5]
        b = str(b).strip() if b else ""
        d = str(d).strip() if d else ""
        if b:                                               # dòng xã/phường
            link = str(e).strip() if e and str(e).strip().startswith("http") else ""
            cur = {"c": str(a or "").strip().zfill(5), "n": b, "v": [], "u": link}
            p["w"].append(cur)
            if d:
                cur["v"].append(d)
        elif d and cur is not None:                         # dòng thôn/tổ dân phố
            cur["v"].append(d)
    out.append(p)
    print(code, p["n"], "-", len(p["w"]), "xã,", sum(len(w["v"]) for w in p["w"]), "thôn")
out.sort(key=lambda p: p["n"])
json.dump(out, open(dst, "w", encoding="utf8"), ensure_ascii=False, separators=(",", ":"))
print("Đã ghi", dst)
