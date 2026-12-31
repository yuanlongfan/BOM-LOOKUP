"""Tab "Thay đổi": đọc bảng trong CHANGE\\<model>\\*.pdf (phiếu thông báo xử lý bất thường).
Chỉ lấy nội dung bảng thay đổi; không lấy chữ ký, không đưa file PDF gốc lên web."""
import csv
import hashlib
import json
import re
import unicodedata
from pathlib import Path

CJK = re.compile(r"[\u3400-\u9fff]")
COLS = [("stage", "異常階段"), ("date", "修改日期"), ("desc", "異常情形描述"), ("temp", "臨時對策"),
        ("fix", "改善對策"), ("stock", "庫存品處理"), ("unit", "負責單位"), ("close", "結案日期")]


def _split(cell):
    """Ô song ngữ: các dòng tiếng Trung trước, từ dòng đầu tiên không có chữ Hán trở đi là tiếng Việt."""
    lines = [l.strip() for l in unicodedata.normalize("NFC", (cell or "").replace("\u00a0", " ")).split("\n") if l.strip()]
    k = next((i for i, l in enumerate(lines) if not CJK.search(l)), len(lines))
    return {"zh": "".join(lines[:k]), "vi": " ".join(lines[k:])}


def _grid(page):
    """Đường kẻ ngang/dọc thật của bảng."""
    H, V = [], []
    for d in page.get_drawings():
        for it in d["items"]:
            if it[0] == "l":
                a, b = it[1], it[2]
                if abs(a.y - b.y) < 1:
                    H.append((a.y, min(a.x, b.x), max(a.x, b.x)))
                elif abs(a.x - b.x) < 1:
                    V.append((a.x, min(a.y, b.y), max(a.y, b.y)))
            elif it[0] == "re":
                r = it[1]
                if r.height < 2:
                    H.append((r.y0, r.x0, r.x1))
                elif r.width < 2:
                    V.append((r.x0, r.y0, r.y1))
                else:
                    H += [(r.y0, r.x0, r.x1), (r.y1, r.x0, r.x1)]
                    V += [(r.x0, r.y0, r.y1), (r.x1, r.y0, r.y1)]
    return H, V


def _merge(vals):
    out = []
    for v in sorted(vals):
        if not out or v - out[-1] > 2:
            out.append(v)
    return out


def parse_pdf(path):
    import fitz
    rows, no = [], ""
    for page in fitz.open(str(path)):
        lines = []  # (tâm x, tâm y, chữ)
        for bl in page.get_text("dict")["blocks"]:
            for ln in bl.get("lines", []):
                t = "".join(sp["text"] for sp in ln["spans"]).strip()
                if t:
                    x0, y0, x1, y1 = ln["bbox"]
                    lines.append(((x0 + x1) / 2, (y0 + y1) / 2, unicodedata.normalize("NFC", t)))
        no = next((t for _, _, t in lines if re.fullmatch(r"\d{12}", t)), no)
        head = next(((x, y) for x, y, t in lines if "修改日期" in t), None)
        if not head:
            continue
        H, V = _grid(page)
        xs = _merge(x for x, y0, y1 in V if y0 - 1 <= head[1] <= y1 + 1)
        ys = _merge(y for y, x0, x1 in H if x0 - 1 <= head[0] <= x1 + 1 and y > head[1])

        def cell(x0, x1, y0, y1):
            got = sorted((y, x, t) for x, y, t in lines if x0 < x < x1 and y0 < y < y1)
            return "\n".join(t for _, _, t in got)

        top = _merge(y for y, x0, x1 in H if x0 - 1 <= head[0] <= x1 + 1 and y < head[1])[-1]
        col = {}
        for x0, x1 in zip(xs, xs[1:]):
            title = cell(x0, x1, top, ys[0]).replace("\n", "")
            for key, zh in COLS:
                if zh in title:
                    col[key] = (x0, x1)
        if "desc" not in col or "fix" not in col:
            continue
        for y0, y1 in zip(ys, ys[1:]):
            raw = {k: cell(x0, x1, y0, y1) for k, (x0, x1) in col.items()}
            if not (raw.get("desc") or raw.get("temp") or raw.get("fix")):
                continue
            if "備註" in "".join(raw.values()):
                break
            row = {k: _split(v) for k, v in raw.items()}
            row["date"] = raw.get("date", "").strip()
            row["close"] = raw.get("close", "").strip()
            row["no"] = no
            rows.append(row)
    return rows


def _load_translated(models, change_dir, report):
    """Phiếu dạng tự do (Excel, có hình) đã dịch sẵn: tools/thay_doi/<model>.json, ảnh ở CHANGE_WEB."""
    root = Path(__file__).resolve().parent
    res, folders = {}, {}
    for f in sorted((root / "thay_doi").glob("*.json")):
        d = json.loads(f.read_text(encoding="utf-8"))
        folders[d["thu_muc"].upper()] = d["file"]
        if d["model"] not in models:
            continue
        src = change_dir / d["thu_muc"] / d["file"]
        if src.exists() and hashlib.md5(src.read_bytes()).hexdigest()[:8] != d["ma_nguon"]:
            report.append(f"Thay đổi {d['model']}: file {d['file']} đã đổi, cần dịch lại")
        for r in d["rows"]:
            for g in [r] + r.get("steps", []) + r.get("tests", []):
                for im in g.get("imgs", []):
                    im["src"] += "?v=" + hashlib.md5((root.parent / im["src"]).read_bytes()).hexdigest()[:8]
        res[d["model"]] = d["rows"]
    return res, folders


def _fill_vi(rows, name, report):
    """Ô trong phiếu chỉ có tiếng Trung: lấy bản dịch ở tools/thay_doi/dich_bo_sung.csv (cột zh, vi)."""
    f = Path(__file__).resolve().parent / "thay_doi" / "dich_bo_sung.csv"
    vi = {}
    if f.exists():
        with open(f, encoding="utf-8-sig", newline="") as fh:
            vi = {r["zh"].strip(): r["vi"].strip() for r in csv.DictReader(fh)}
    for r in rows:
        for k in ("stage", "desc", "temp", "fix"):
            c = r.get(k)
            if c and c["zh"] and not c["vi"]:
                c["vi"] = vi.get(c["zh"], "")
                if not c["vi"]:
                    report.append(f"Thay đổi {name}: chưa có tiếng Việt: {c['zh']}")


def build_changes(change_dir, models, report):
    changes, done = _load_translated(models, change_dir, report)
    if not change_dir.is_dir():
        return changes
    ids = {m.upper(): m for m in models}
    for folder in sorted(p for p in change_dir.iterdir() if p.is_dir()):
        if folder.name.strip().upper() in done:
            for f in folder.iterdir():
                if f.is_file() and not f.name.startswith("~$") and f.name != done[folder.name.strip().upper()]:
                    report.append(f"Thay đổi: file mới chưa xử lý {folder.name}\\{f.name}")
            continue
        model = ids.get(folder.name.strip().upper())
        if not model:
            report.append(f"Thay đổi: thư mục không khớp model nào (bỏ qua): {folder.name}")
            continue
        for f in sorted(folder.glob("*.pdf")):
            try:
                rows = parse_pdf(f)
            except Exception as e:  # noqa
                report.append(f"Thay đổi: lỗi đọc {folder.name}\\{f.name}: {e!r}")
                continue
            if rows:
                _fill_vi(rows, model, report)
                changes.setdefault(model, []).extend(rows)
            else:
                report.append(f"Thay đổi: không đọc được bảng trong {folder.name}\\{f.name}")
    report.append("Thay đổi: " + (", ".join(f"{m} ({len(r)} mục)" for m, r in changes.items()) or "chưa có"))
    return changes
