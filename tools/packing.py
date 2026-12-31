# -*- coding: utf-8 -*-
"""Đọc thư mục PACKING: mỗi model một file PDF "HƯỚNG DẪN ĐÓNG GÓI" (tiếng Việt).

Mỗi PDF gồm:
  - trang sơ đồ đóng gói (ảnh chụp thùng, có đánh số)
  - trang "Vật liệu và quy cách đóng gói": bảng vật liệu, bảng chú thích số, (tuỳ chọn) lưu ý đóng gói
  - các trang ảnh phóng to / ảnh minh hoạ bổ sung
Từ đó lấy: ảnh (ghi ra WebP), bảng vật liệu, chú thích số, lưu ý. Chữ đã là tiếng Việt nên không cần dịch.

Dùng từ build_bom_data.py:  from packing import build_packing
"""
import hashlib
import io
import re
import shutil
import unicodedata
from pathlib import Path

RE_NUM = re.compile(r"^\d{1,2}$")
SOFT = "­"


# ----------------------------------------------------------------- văn bản
def _nfc(s):
    return unicodedata.normalize("NFC", s or "").replace(" ", " ")


def _clean(s):
    return re.sub(r"\s+", " ", _nfc(s).replace(SOFT, "-")).strip()


def _words(page):
    return [(w[0], w[1], w[2], w[3], _nfc(w[4]).replace(SOFT, "-")) for w in page.get_text("words")]


def _line_y(words, text):
    """y0 của từ đầu tiên có nội dung `text` (so khớp từ đầu dòng tiêu đề)."""
    for w in sorted(words, key=lambda w: (w[1], w[0])):
        if w[4] == text:
            return w
    return None


def _join(ws):
    ws = sorted(ws, key=lambda w: (round(w[1] / 4), w[0]))
    return _clean(" ".join(w[4] for w in ws))


def parse_meta(page):
    t = _nfc(page.get_text())
    m = re.search(r"Model công ty:\s*([^|\n]*)", t)
    return _clean(m.group(1)) if m else ""


def parse_guide_page(page):
    """Trang 'Vật liệu và quy cách đóng gói' -> (materials, legend, notes)."""
    words = _words(page)
    footer = _line_y(words, "TÀI")
    fy = footer[1] if footer else page.rect.height
    d_mat = next((w for w in words if w[4] == "DANH"), None)
    d_leg = next((w for w in words if w[4] == "CHÚ"), None)
    d_note = next((w for w in words if w[4] == "LƯU"), None)
    materials, legend, notes = [], [], []

    # ---- bảng vật liệu
    if d_mat:
        end = min([w[1] for w in (d_leg, d_note) if w] + [fy])
        zone = [w for w in words if d_mat[3] <= w[1] < end - 1]
        hdr_y = next((w[1] for w in zone if w[4] == "STT"), None)
        if hdr_y is not None:
            hdr = [w for w in zone if abs(w[1] - hdr_y) < 4]
            x_stt = next(w for w in hdr if w[4] == "STT")
            x_name = next((w for w in hdr if w[4] == "Tên"), None)
            x_spec = next((w for w in hdr if w[4] == "Quy"), None)
            x_qty = next((w for w in hdr if w[4] == "SL"), None)
            body = [w for w in zone if w[1] > hdr_y + 8]
            nums = sorted([w for w in body if abs(w[0] - x_stt[0]) < 14 and RE_NUM.match(w[4])], key=lambda w: w[1])
            for i, n in enumerate(nums):
                y0 = n[1] - 3
                y1 = nums[i + 1][1] - 3 if i + 1 < len(nums) else end
                row = [w for w in body if y0 <= w[1] < y1 and w is not n]
                nm = _join([w for w in row if x_name[0] - 6 <= w[0] < x_spec[0] - 6])
                sp = _join([w for w in row if x_spec[0] - 6 <= w[0] < x_qty[0] - 28])
                q = _join([w for w in row if w[0] >= x_qty[0] - 28])
                if nm:
                    materials.append({"no": int(n[4]), "name": nm, "spec": sp, "qty": q, "cancelled": bool(re.search(r"hủy|huỷ|hủy bỏ", q, re.I))})

    # ---- chú thích số (2 cặp cột STT / Bộ phận)
    if d_leg:
        end = min([w[1] for w in (d_note,) if w] + [fy])
        zone = [w for w in words if d_leg[3] <= w[1] < end - 1]
        hdr_y = next((w[1] for w in zone if w[4] == "STT"), None)
        if hdr_y is not None:
            hdr = sorted([w for w in zone if abs(w[1] - hdr_y) < 4 and w[4] in ("STT", "Bộ")], key=lambda w: w[0])
            stts = [w for w in hdr if w[4] == "STT"]
            body = [w for w in zone if w[1] > hdr_y + 8]
            cols = [(s[0], stts[i + 1][0] if i + 1 < len(stts) else 10 ** 6) for i, s in enumerate(stts)]
            for cx0, cx1 in cols:
                nums = sorted([w for w in body if abs(w[0] - cx0) < 14 and RE_NUM.match(w[4])], key=lambda w: w[1])
                for n in nums:
                    row = [w for w in body if abs(w[1] - n[1]) < 5 and cx0 + 20 <= w[0] < cx1 - 4 and w is not n]
                    nm = _join(row)
                    if nm:
                        legend.append({"no": int(n[4]), "name": nm})
            legend.sort(key=lambda r: r["no"])

    # ---- lưu ý: mỗi dòng là một ý; dòng bắt đầu bằng chữ thường là phần nối tiếp của ý trước
    if d_note:
        zone = [w for w in words if d_note[3] <= w[1] < fy - 1]
        lines = {}
        for w in zone:
            lines.setdefault(round(w[1] / 4), []).append(w)
        for k in sorted(lines):
            t = _join(lines[k])
            if not t or t.startswith("LƯU Ý"):
                continue
            if notes and t[0].islower():
                notes[-1] += " " + t
            else:
                notes.append(t)
    return materials, legend, notes


# ----------------------------------------------------------------- ảnh
def _ahash(im):
    g = im.convert("L").resize((16, 16))
    px = list(g.getdata())
    avg = sum(px) / len(px)
    return sum(1 << i for i, v in enumerate(px) if v >= avg)


def _hamming(a, b):
    return bin(a ^ b).count("1")


def collect_images(doc):
    """Ảnh nhúng trong PDF, bỏ trùng (ảnh trang sơ đồ và ảnh phóng to là cùng một ảnh -> giữ bản lớn)."""
    from PIL import Image
    found = []  # [(order, im, hash)]
    seen_xref = set()
    order = 0
    for p in doc:
        for info in p.get_images(full=True):
            xref = info[0]
            if xref in seen_xref:
                continue
            seen_xref.add(xref)
            try:
                raw = doc.extract_image(xref)
                im = Image.open(io.BytesIO(raw["image"]))
                im.load()
            except Exception:  # noqa
                continue
            if im.width < 120 or im.height < 120:
                continue
            found.append([order, im, _ahash(im)])
            order += 1
    keep = []
    for item in found:
        dup = next((k for k in keep if _hamming(k[2], item[2]) <= 8), None)
        if dup is None:
            keep.append(item)
        elif item[1].width * item[1].height > dup[1].width * dup[1].height:
            dup[1] = item[1]  # giữ bản lớn hơn nhưng giữ vị trí của lần xuất hiện đầu
    keep.sort(key=lambda k: k[0])
    return [k[1] for k in keep]


def _text_rot(page):
    """Góc xoay để chữ trên trang nằm ngang (trang quét/ghép bị xoay 90°)."""
    from collections import Counter
    c = Counter()
    for b in page.get_text("dict")["blocks"]:
        for ln in b.get("lines", []):
            dx, dy = ln["dir"]
            c[(round(dx), round(dy))] += sum(len(sp["text"].strip()) for sp in ln["spans"])
    d = c.most_common(1)[0][0] if c else (1, 0)
    return {(1, 0): 0, (0, 1): 90, (0, -1): -90, (-1, 0): 180}.get(d, 0)


def _trim_white(im, thr=235, pad=8):
    """Cắt bỏ lề trắng (bản scan có khoảng trắng lớn phía trên/dưới)."""
    g = im.convert("L").point(lambda v: 255 if v < thr else 0)
    box = g.getbbox()
    if not box:
        return im
    x0, y0, x1, y1 = box
    if (x1 - x0) * (y1 - y0) > 0.97 * im.width * im.height:
        return im
    return im.crop((max(0, x0 - pad), max(0, y0 - pad), min(im.width, x1 + pad), min(im.height, y1 + pad)))


def render_photo_area(doc, dpi=170):
    """PDF không theo mẫu hướng dẫn tiếng Việt (bản gốc chữ Trung, ảnh ghép nhiều mảnh): chụp nguyên vùng chứa ảnh của từng trang,
    giữ cả số đánh dấu vẽ đè lên ảnh, rồi xoay cho đúng chiều theo hướng chữ trên trang."""
    import fitz
    from PIL import Image
    out = []
    for p in doc:
        rects = [r for info in p.get_images(full=True) for r in p.get_image_rects(info[0])]
        rects = [r for r in rects if r.width > 40 and r.height > 40]
        if not rects:
            continue
        clip = fitz.Rect(rects[0])
        for r in rects[1:]:
            clip |= r
        clip &= p.rect
        pix = p.get_pixmap(dpi=dpi, clip=clip)
        im = Image.open(io.BytesIO(pix.tobytes("png")))
        ang = _text_rot(p)
        if ang:
            im = im.rotate(ang, expand=True)
        out.append(_trim_white(im))
    return out


def pptx_images(path):
    """Ảnh từng trang chiếu của file PowerPoint. Ưu tiên xuất nguyên trang bằng PowerPoint (giữ chữ, mũi tên),
    nếu máy không có PowerPoint thì lấy các ảnh nhúng trong file."""
    import subprocess
    import tempfile
    import zipfile
    from PIL import Image
    out = []
    # trang đã xuất được lưu lại, để máy không có/không gọi được PowerPoint vẫn dựng đúng
    cache = Path(__file__).resolve().parent / "pptx_cache" / (path.stem + "-" + hashlib.md5(path.read_bytes()).hexdigest()[:8])
    for f in sorted(cache.glob("slide*.webp")):
        im = Image.open(f)
        im.load()
        out.append(im)
    if out:
        return out
    tmp = Path(tempfile.mkdtemp(prefix="pk_ppt_"))
    ps = (
        "$ErrorActionPreference='Stop';"
        "$pp=New-Object -ComObject PowerPoint.Application;"
        f"$p=$pp.Presentations.Open('{path}',$true,$false,$false);"
        "$i=0;foreach($s in $p.Slides){$i++;"
        f"$s.Export('{tmp}\\slide'+('{{0:D3}}' -f $i)+'.png','PNG',1600,900)}};"
        "$p.Close();$pp.Quit()"
    )
    try:
        subprocess.run(["powershell", "-NoProfile", "-NonInteractive", "-Command", ps], check=True, timeout=300,
                       capture_output=True)
        for f in sorted(tmp.glob("slide*.png")):
            im = Image.open(f)
            im.load()
            out.append(im)
        if out:
            cache.mkdir(parents=True, exist_ok=True)
            for i, im in enumerate(out, 1):
                im.save(cache / f"slide{i:03d}.webp", "WEBP", quality=92)
    except Exception:  # noqa  (không có PowerPoint) -> ảnh nhúng
        out = []
    if not out and path.suffix.lower() == ".pptx":
        with zipfile.ZipFile(path) as z:
            for n in sorted(z.namelist()):
                if n.startswith("ppt/media/") and Path(n).suffix.lower() in (".jpg", ".jpeg", ".png"):
                    im = Image.open(io.BytesIO(z.read(n)))
                    im.load()
                    if im.width >= 300 and im.height >= 300:
                        out.append(im)
    shutil.rmtree(tmp, ignore_errors=True)
    return out


def _load_notes():
    """tools/dong_goi_ghichu.csv: model, ghi_chu (lưu ý đóng gói bổ sung, tiếng Việt; mỗi dòng một ý)."""
    import csv
    d = {}
    f = Path(__file__).resolve().parent / "dong_goi_ghichu.csv"
    if f.exists():
        with open(f, encoding="utf-8-sig", newline="") as fh:
            for r in csv.DictReader(fh):
                m, t = (r.get("model") or "").strip(), (r.get("ghi_chu") or "").strip()
                if m and t:
                    d.setdefault(m, []).append(t)
    return d


def _save_webp(im, dest, max_side=1400, quality=78):
    from PIL import Image
    im = im.convert("RGB")
    im.thumbnail((max_side, max_side), Image.LANCZOS)
    dest.parent.mkdir(parents=True, exist_ok=True)
    im.save(dest, "WEBP", quality=quality, method=6)
    return dest.stat().st_size


def _src_key(files):
    return hashlib.md5(b"".join(f.read_bytes() for f in sorted(files, key=lambda f: f.name.lower()))).hexdigest()[:8]


def _apply_edits(m, files, images, report):
    """Ảnh đã xoay ngang / Việt hóa chữ nằm ở tools/dong_goi_sua (danh_sach.csv: anh, ma_nguon, viec = sua | bo).
    File gốc của model đổi (mã nguồn khác) thì dùng lại ảnh gốc và báo để sửa lại."""
    import csv
    from PIL import Image
    folder = Path(__file__).resolve().parent / "dong_goi_sua"
    lst = folder / "danh_sach.csv"
    if not lst.exists():
        return images
    with lst.open(encoding="utf-8-sig", newline="") as fh:
        rows = {r["anh"]: r for r in csv.DictReader(fh) if r["anh"].rsplit("-", 1)[0] == m}
    if not rows:
        return images
    key = _src_key(files)
    if any(r["ma_nguon"] != key for r in rows.values()):
        report.append(f"Đóng gói {m}: file gốc đã đổi, đang hiện ảnh gốc - cần xoay/Việt hóa lại: {sorted(rows)}")
        return images
    out = []
    for i, im in enumerate(images, 1):
        r = rows.get(f"{m}-{i}")
        if r and r["viec"] == "bo":
            continue
        if r:
            im = Image.open(folder / f"{m}-{i}.webp")
            im.load()
        out.append(im)
    return out


def _load_rot():
    """tools/dong_goi_xoay.csv: anh (vd GAR56-1), goc (90 = quay trái, -90 = quay phải, 180)."""
    import csv
    d = {}
    f = Path(__file__).resolve().parent / "dong_goi_xoay.csv"
    if f.exists():
        with open(f, encoding="utf-8-sig", newline="") as fh:
            for r in csv.DictReader(fh):
                try:
                    if (r.get("anh") or "").strip():
                        d[r["anh"].strip()] = int(r.get("goc") or 0)
                except ValueError:
                    pass
    return d


ROT = _load_rot()
NOTES = _load_notes()


# ----------------------------------------------------------------- chính
def build_packing(pack_dir, out_dir, models, report):
    """Trả về {model: {"imgs": [...], "materials": [...], "legend": [...], "notes": [...], "company": str, "src": str}}."""
    result = {}
    if not pack_dir.is_dir():
        report.append("Đóng gói: không thấy thư mục " + str(pack_dir))
        return result
    import fitz
    shutil.rmtree(out_dir, ignore_errors=True)
    total, errors = 0, []
    # mỗi model: <model>.pdf (hướng dẫn) và/hoặc ảnh rời <model>.jpg/.png/.webp (hoặc <model>-2.jpg ...)
    IMG = {".jpg", ".jpeg", ".png", ".webp"}
    PPT = {".pptx", ".ppt"}
    files = sorted(p for p in pack_dir.iterdir() if p.is_file() and not p.name.startswith("~$") and (p.suffix.lower() == ".pdf" or p.suffix.lower() in IMG | PPT))
    # thư mục con mang tên model (vd PACKING\P104\P104-1.jpg): lấy các ảnh/PDF bên trong, gán cho model đó
    for d in sorted(p for p in pack_dir.iterdir() if p.is_dir() and p.name in models):
        files += sorted(f for f in d.rglob("*") if f.is_file() and not f.name.startswith("~$") and (f.suffix.lower() == ".pdf" or f.suffix.lower() in IMG | PPT))
    def model_of(p):
        if p.parent != pack_dir and p.parent.name in models:
            return p.parent.name
        st = p.stem
        if st in models:
            return st
        b = re.sub(r"[-_ ]\d+$", "", st)  # F454L-2.jpg -> F454L
        return b if b in models else None
    unknown = sorted({p.stem for p in files if not model_of(p)})
    by_model = {}
    for f in files:
        m = model_of(f)
        if m:
            by_model.setdefault(m, []).append(f)
    for m, fs in sorted(by_model.items()):
        pdfs, seen_pdf = [], set()
        for f in fs:
            if f.suffix.lower() == ".pdf" and f.name.lower() not in seen_pdf:
                seen_pdf.add(f.name.lower())
                pdfs.append(f)
        pics = [f for f in fs if f.suffix.lower() in IMG]
        ppts = [f for f in fs if f.suffix.lower() in PPT]
        if ppts:  # PowerPoint -> ảnh từng trang, thêm vào sau ảnh của PDF
            try:
                ppt_imgs = [im for f in ppts for im in pptx_images(f)]
            except Exception as e:  # noqa
                ppt_imgs = []
                errors.append(f"{m}: {e!r}")
        else:
            ppt_imgs = []
        if not pdfs:
            try:
                from PIL import Image
                images = [Image.open(f) for f in pics]
                for im in images:
                    im.load()
                images += ppt_imgs
            except Exception as e:  # noqa
                errors.append(f"{m}: {e!r}")
                continue
            images = _apply_edits(m, fs, images, report)
            outs = []
            for i, im in enumerate(images, 1):
                ang = ROT.get(f"{m}-{i}")
                if ang:
                    im = im.rotate(ang, expand=True)
                dest = out_dir / f"{m}-{i}.webp"
                total += _save_webp(im, dest)
                outs.append(f"PACKING_WEB/{m}-{i}.webp?v=" + hashlib.md5(dest.read_bytes()).hexdigest()[:8])  # đổi ảnh -> đổi link, trình duyệt không dùng ảnh cũ
            result[m] = {"imgs": outs, "materials": [], "legend": [], "notes": list(NOTES.get(m, [])), "company": "", "src": ", ".join(f.name for f in pics + ppts)}
            continue
        f = pdfs[0]
        try:
            doc = fitz.open(str(f))
            materials, legend, notes, company = [], [], [], ""
            for p in doc:
                company = company or parse_meta(p)
                if "Vật liệu và quy cách" in _nfc(p.get_text()):
                    mt, lg, nt = parse_guide_page(p)
                    materials += mt
                    legend += lg
                    notes += nt
            is_guide = any("Vật liệu và quy cách" in _nfc(p.get_text()) or "HƯỚNG DẪN ĐÓNG GÓI" in _nfc(p.get_text()) for p in doc)
            images = collect_images(doc) if is_guide else render_photo_area(doc)
            doc.close()
            images += ppt_imgs
            if pics:  # ảnh rời bổ sung cùng model
                from PIL import Image
                for pf in pics:
                    im = Image.open(pf)
                    im.load()
                    images.append(im)
        except Exception as e:  # noqa
            errors.append(f"{f.name}: {e!r}")
            continue
        images = _apply_edits(m, fs, images, report)
        outs = []
        for i, im in enumerate(images, 1):
            ang = ROT.get(f"{m}-{i}")
            if ang:
                im = im.rotate(ang, expand=True)
            dest = out_dir / f"{m}-{i}.webp"
            total += _save_webp(im, dest)
            outs.append(f"PACKING_WEB/{m}-{i}.webp?v=" + hashlib.md5(dest.read_bytes()).hexdigest()[:8])  # đổi ảnh -> đổi link, trình duyệt không dùng ảnh cũ
        result[m] = {"imgs": outs, "materials": materials, "legend": legend, "notes": notes + NOTES.get(m, []), "company": company, "src": ", ".join([f.name] + [x.name for x in pics + ppts])}
    missing = sorted(models - set(result))
    report.append(f"Đóng gói: {len(result)}/{len(models)} model có hướng dẫn; ảnh WebP {total / 1048576:.1f} MB ({sum(len(v['imgs']) for v in result.values())} ảnh)")
    report.append("Đóng gói - model chưa có file PDF/ảnh: " + str(missing))
    report.append("Đóng gói - file không khớp model nào (bỏ qua): " + str(unknown))
    report.append("Đóng gói - có bảng vật liệu: %d model; có chú thích số: %d model; có lưu ý: %d model" % (
        sum(1 for v in result.values() if v["materials"]), sum(1 for v in result.values() if v["legend"]), sum(1 for v in result.values() if v["notes"])))
    report.append("Đóng gói - không có ảnh: " + str(sorted(k for k, v in result.items() if not v["imgs"])))
    if errors:
        report.append("Đóng gói - file lỗi: " + str(errors))
    return result
