# -*- coding: utf-8 -*-
"""Read text, tables and images out of common document formats.

Usage:
    read_doc.py FILE [--images DIR] [--pages 1-5] [--sheet NAME]
                     [--max-rows 200] [--max-chars 200000]

Supported: .docx/.dotx, .pptx/.potx, .xlsx/.xlsm, .pdf, plus legacy
.doc/.ppt/.xls when LibreOffice is available.
"""
import argparse
import os
import re
import shutil
import subprocess
import sys
import tempfile
import zipfile

try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")
except Exception:
    pass

_SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))


def _first_existing(candidates):
    for cand in candidates:
        if cand and os.path.isfile(cand):
            return cand
    return None


def find_tool(name):
    """Locate a poppler executable: env override, PATH, then local bin."""
    exe = name + (".exe" if os.name == "nt" else "")
    candidates = []
    env_dir = os.environ.get("DOC_READER_POPPLER_BIN")
    if env_dir:
        candidates.append(os.path.join(env_dir, exe))
    candidates.append(os.path.join(_SCRIPT_DIR, "bin", exe))
    hit = _first_existing(candidates)
    if hit:
        return hit
    return shutil.which(name)


def find_soffice():
    """Locate LibreOffice's soffice executable."""
    env_path = os.environ.get("DOC_READER_SOFFICE")
    if env_path and os.path.isfile(env_path):
        return env_path
    for name in ("soffice", "soffice.com", "libreoffice"):
        hit = shutil.which(name)
        if hit:
            return hit
    candidates = []
    if os.name == "nt":
        for base in (os.environ.get("ProgramFiles"), os.environ.get("ProgramFiles(x86)")):
            if base:
                candidates.append(os.path.join(base, "LibreOffice", "program", "soffice.com"))
    else:
        candidates += ["/usr/bin/soffice", "/usr/local/bin/soffice", "/opt/libreoffice/program/soffice"]
    return _first_existing(candidates)


def table_md(rows):
    rows = [[("" if c is None else str(c)) for c in r] for r in rows]
    rows = [r for r in rows if any(c.strip() for c in r)]
    if not rows:
        return ""
    width = max(len(r) for r in rows)
    rows = [r + [""] * (width - len(r)) for r in rows]

    def esc(c):
        return c.replace("\\", "\\\\").replace("|", "\\|").replace("\r", "").replace("\n", " ").strip()

    lines = ["| " + " | ".join(esc(c) for c in rows[0]) + " |"]
    lines.append("|" + "---|" * width)
    for r in rows[1:]:
        lines.append("| " + " | ".join(esc(c) for c in r) + " |")
    return "\n".join(lines)


def heading_prefix(style_name):
    m = re.search(r"(\d+)", style_name or "")
    if (style_name or "").lower().startswith(("heading", "标题")) and m:
        level = min(int(m.group(1)), 6)
        return "#" * level
    return ""


def save_images(items, images_dir, tag):
    if not images_dir:
        return ""
    os.makedirs(images_dir, exist_ok=True)
    saved = []
    for idx, (ext, blob) in enumerate(items, 1):
        ext = (ext or "bin").lower().strip(".")
        fn = os.path.join(images_dir, f"{tag}_{idx:03d}.{ext}")
        with open(fn, "wb") as f:
            f.write(blob)
        saved.append(fn)
    if not saved:
        return ""
    lines = ["", "## 图片文件", ""]
    lines += [f"- {p}" for p in saved]
    return "\n".join(lines)


def extract_docx(path, images_dir):
    from docx import Document
    from docx.oxml.ns import qn
    from docx.table import Table
    from docx.text.paragraph import Paragraph

    doc = Document(path)
    out = []
    for child in doc.element.body.iterchildren():
        if child.tag == qn("w:p"):
            p = Paragraph(child, doc)
            text = p.text.strip()
            if not text:
                continue
            prefix = heading_prefix(p.style.name if p.style is not None else "")
            out.append((prefix + " " + text) if prefix else text)
        elif child.tag == qn("w:tbl"):
            t = Table(child, doc)
            rows = [[c.text for c in row.cells] for row in t.rows]
            out.append(table_md(rows))

    body = "\n\n".join(x for x in out if x)
    imgs = []
    with zipfile.ZipFile(path) as z:
        for name in z.namelist():
            if name.startswith("word/media/") and not name.endswith("/"):
                ext = name.rsplit(".", 1)[-1] if "." in name else "bin"
                imgs.append((ext, z.read(name)))
    return body + save_images(sorted(imgs), images_dir, "docx")


def iter_shapes(shapes):
    for shape in shapes:
        yield shape
        try:
            if shape.shape_type is not None and int(shape.shape_type) == 6:  # GROUP
                yield from iter_shapes(shape.shapes)
        except Exception:
            pass


def extract_pptx(path, images_dir):
    from pptx import Presentation
    from pptx.enum.shapes import MSO_SHAPE_TYPE

    prs = Presentation(path)
    out = []
    imgs = []
    for i, slide in enumerate(prs.slides, 1):
        out.append(f"## 第 {i} 页")
        title = ""
        try:
            if slide.shapes.title is not None:
                title = slide.shapes.title.text.strip()
        except Exception:
            pass
        if title:
            out.append(f"### {title}")
        for shape in iter_shapes(slide.shapes):
            try:
                if shape.has_text_frame:
                    text = "\n".join(
                        p.text.strip() for p in shape.text_frame.paragraphs if p.text.strip()
                    )
                    if text and text != title:
                        out.append(text)
                if shape.has_table:
                    rows = [[c.text for c in row.cells] for row in shape.table.rows]
                    out.append(table_md(rows))
                if shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
                    im = shape.image
                    imgs.append((im.ext, im.blob))
            except Exception:
                continue
    body = "\n\n".join(out)
    return body + save_images(imgs, images_dir, "pptx")


def parse_pages(spec):
    if not spec:
        return None
    if re.fullmatch(r"\d+", spec):
        return spec, spec
    m = re.fullmatch(r"(\d+)\s*-\s*(\d+)", spec)
    if m:
        return m.group(1), m.group(2)
    raise SystemExit("--pages 格式应为 3 或 2-5")


def extract_pdf(path, images_dir, pages):
    exe = find_tool("pdftotext")
    if not exe:
        raise SystemExit("找不到 pdftotext，请确认 poppler 已安装")
    args = [exe, "-layout", "-enc", "UTF-8"]
    span = parse_pages(pages)
    if span:
        args += ["-f", span[0], "-l", span[1]]
    args += [path, "-"]
    r = subprocess.run(args, capture_output=True)
    text = r.stdout.decode("utf-8", "replace")
    if not text.strip():
        text = r.stderr.decode("utf-8", "replace")
    body = text.strip()
    if not body and not images_dir:
        body = "（该 PDF 没有可提取的文字层，可能是扫描件。加 --images <目录> 导出页面图后再读图。）"

    extra = ""
    pimg = find_tool("pdfimages")
    if images_dir and pimg:
        os.makedirs(images_dir, exist_ok=True)
        prefix = os.path.join(images_dir, "pdfimg")
        subprocess.run([pimg, "-png", "-p", path, prefix], capture_output=True)
        found = sorted(
            os.path.join(images_dir, f)
            for f in os.listdir(images_dir)
            if f.startswith("pdfimg")
        )
        if found:
            extra = "\n\n## 图片文件\n\n" + "\n".join(f"- {p}" for p in found)
    return body + extra


def extract_xlsx(path, sheet, max_rows):
    import openpyxl

    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    out = []
    for ws in wb.worksheets:
        if sheet and ws.title != sheet:
            continue
        rows = []
        for row in ws.iter_rows(values_only=True):
            rows.append(["" if v is None else str(v) for v in row])
            if len(rows) >= max_rows:
                rows.append([f"……（仅显示前 {max_rows} 行）"])
                break
        out.append(f"## 工作表: {ws.title}\n\n{table_md(rows)}")
    if not out:
        raise SystemExit(f"没有找到工作表 {sheet!r}")
    return "\n\n".join(out)


def make_workdir():
    """LibreOffice needs a writable scratch dir; fresh subdirs under %TEMP%
    are often denied by the sandbox, so prefer the workspace."""
    candidates = []
    if os.environ.get("DSH_DOC_TMP"):
        candidates.append(os.environ["DSH_DOC_TMP"])
    candidates.append(os.path.join(os.getcwd(), "_doc_tmp"))
    for cand in candidates:
        try:
            os.makedirs(cand, exist_ok=True)
            probe = os.path.join(cand, ".write_test")
            with open(probe, "w") as fh:
                fh.write("x")
            os.remove(probe)
            return cand
        except OSError:
            continue
    return tempfile.mkdtemp(prefix="docread_")


def convert_legacy(path):
    soffice = find_soffice()
    if not soffice:
        raise SystemExit("找不到 LibreOffice（soffice），无法转换 .doc/.ppt/.xls；可设置 DOC_READER_SOFFICE 指向可执行文件")
    outdir = make_workdir()
    # LibreOffice crashes when its default user profile is not writable,
    # so give every conversion its own throwaway profile.
    profile = "file:///" + os.path.join(outdir, "loprofile").replace("\\", "/")
    target = {".doc": "docx", ".ppt": "pptx", ".xls": "xlsx"}[os.path.splitext(path)[1].lower()]
    r = subprocess.run(
        [soffice, "--headless", "--norestore", f"-env:UserInstallation={profile}",
         "--convert-to", target, "--outdir", outdir, path],
        capture_output=True,
    )
    stem = os.path.splitext(os.path.basename(path))[0]
    produced = os.path.join(outdir, stem + "." + target)
    if not os.path.isfile(produced):
        raise SystemExit(
            "LibreOffice 转换失败：" + r.stderr.decode("utf-8", "replace")[:500]
        )
    return produced, outdir


def main(argv=None):
    ap = argparse.ArgumentParser(description="读取文档正文、表格与图片")
    ap.add_argument("path")
    ap.add_argument("--images", help="导出图片到该目录")
    ap.add_argument("--pages", help="PDF 页码范围，如 3 或 2-5")
    ap.add_argument("--sheet", help="xlsx 只读某个工作表")
    ap.add_argument("--max-rows", type=int, default=200)
    ap.add_argument("--max-chars", type=int, default=200000)
    args = ap.parse_args(argv)

    path = os.path.abspath(args.path)
    if not os.path.isfile(path):
        raise SystemExit("文件不存在: " + path)

    ext = os.path.splitext(path)[1].lower()
    legacy_dir = None
    if ext in (".doc", ".ppt", ".xls"):
        path, legacy_dir = convert_legacy(path)
        ext = os.path.splitext(path)[1].lower()

    try:
        if ext in (".docx", ".dotx", ".docm"):
            text = extract_docx(path, args.images)
        elif ext in (".pptx", ".potx", ".pptm"):
            text = extract_pptx(path, args.images)
        elif ext == ".pdf":
            text = extract_pdf(path, args.images, args.pages)
        elif ext in (".xlsx", ".xlsm", ".xltx"):
            text = extract_xlsx(path, args.sheet, args.max_rows)
        else:
            raise SystemExit("不支持的格式: " + ext)
    finally:
        if legacy_dir:
            shutil.rmtree(legacy_dir, ignore_errors=True)

    if len(text) > args.max_chars:
        text = text[: args.max_chars] + f"\n\n……（已截断，全文超过 {args.max_chars} 字符）"
    print(text)


if __name__ == "__main__":
    main()
