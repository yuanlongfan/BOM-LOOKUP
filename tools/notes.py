"""Tab "Chú ý": đọc NOTE\\<model>\\ (file .txt + ảnh), ghi ảnh WebP vào NOTE_WEB."""
import hashlib
import re
import unicodedata

IMG_EXT = {".png", ".jpg", ".jpeg", ".webp"}


def _read(path):
    raw = path.read_bytes()
    for enc in ("utf-8-sig", "utf-16", "cp1258"):
        if enc == "utf-16" and raw[:2] not in (b"\xff\xfe", b"\xfe\xff"):
            continue
        try:
            return unicodedata.normalize("NFC", raw.decode(enc))
        except UnicodeDecodeError:
            pass
    return raw.decode("utf-8", "replace")


def build_notes(note_dir, out_dir, models, report):
    notes, keep = {}, set()
    if not note_dir.is_dir():
        return notes
    ids = {m.upper(): m for m in models}
    for folder in sorted(p for p in note_dir.iterdir() if p.is_dir()):
        model = ids.get(folder.name.strip().upper())
        if not model:
            report.append(f"Chú ý: thư mục không khớp model nào (bỏ qua): {folder.name}")
            continue
        text, imgs = [], []
        for f in sorted(folder.iterdir()):
            if f.suffix.lower() == ".txt":
                for line in _read(f).splitlines():
                    line = re.sub(r"^\s*Chú ý\s*:\s*", "", line, flags=re.I).strip()
                    if line:
                        text.append(line)
            elif f.suffix.lower() in IMG_EXT:
                from PIL import Image, ImageOps
                im = ImageOps.exif_transpose(Image.open(f)).convert("RGB")
                im.thumbnail((1600, 1600))
                out_dir.mkdir(exist_ok=True)
                out = out_dir / f"{model}-{len(imgs) + 1}.webp"
                im.save(out, "WEBP", quality=85)
                keep.add(out.name)
                ver = hashlib.md5(out.read_bytes()).hexdigest()[:8]
                imgs.append(f"{out_dir.name}/{out.name}?v={ver}")
        if text or imgs:
            notes[model] = {"text": text, "imgs": imgs}
    if out_dir.is_dir():
        for old in out_dir.glob("*.webp"):
            if old.name not in keep:
                old.unlink()
    report.append(f"Chú ý: {len(notes)} model có ghi chú {sorted(notes)}")
    return notes
