# This script scans a root folder for subfolders that each contain
# two Word files: `封面描述.docx` and `内容.docx`. It extracts fields
# and compiles them into a single Excel with the exact header format
# the user provided. The "窗口" column is left blank as requested.
#
# Assumptions:
# - Root is /mnt/data (where the user uploaded files). You can change ROOT
#   to any path if needed.
# - If no subfolders exist but the two DOCX are found at root, we still
#   create one row using the root folder's name.
#
# Note: We avoid python-docx dependency by parsing DOCX (a zip) directly.

import os, zipfile, re
import pandas as pd
from pathlib import Path
from typing import Tuple, Optional

ROOT = Path(r"C:\Users\jiale\Desktop\机票A环")


# ---- Helpers to read text from .docx (zip) ----
def read_docx_text(docx_path: Path) -> str:
    with zipfile.ZipFile(docx_path, 'r') as z:
        # document.xml holds main body
        with z.open('word/document.xml') as f:
            xml = f.read().decode('utf-8', errors='ignore')
    # Replace XML tags with newlines where appropriate.
    # A simple approach: split by <w:p> paragraph boundaries.
    # We'll remove tags afterwards.
    # Ensure newlines between runs/paragraphs.
    # Not a perfect parser but sufficient for labeled lines.
    text = re.sub(r'<w:tab[^>]*?>', '    ', xml)
    # Replace paragraph ends with newline
    text = re.sub(r'</w:p>', '\n', text)
    # Remove all other tags
    text = re.sub(r'<[^>]+>', '', text)
    # Unescape basic XML entities if any
    text = (text.replace('&amp;', '&')
            .replace('&lt;', '<')
            .replace('&gt;', '>')
            .replace('&quot;', '"')
            .replace('&apos;', "'"))
    # Normalize whitespace
    lines = [ln.strip() for ln in text.splitlines()]
    text_clean = "\n".join([ln for ln in lines if ln != ""])
    return text_clean

def extract_by_label(full_text: str, label: str) -> Optional[str]:
    # Accept both fullwidth and halfwidth colon after the label
    # Capture until next label or end.
    # We'll search line-wise for robustness.
    lines = full_text.splitlines()
    out_lines = []
    capture = False
    # valid labels we might see
    labels = ["封面大标题", "封面小标题", "封面底部文字", "笔记标题", "笔记内容"]
    for ln in lines:
        # Is this a label line?
        m = re.match(r'^\s*(封面大标题|封面小标题|封面底部文字|笔记标题|笔记内容)\s*[：:]\s*(.*)$', ln)
        if m:
            current_label = m.group(1)
            rest = m.group(2).strip()
            if current_label == label:
                capture = True
                # start new buffer
                out_lines = [rest] if rest else []
            else:
                # if we were capturing and hit a new label, stop
                if capture:
                    break
                else:
                    continue
        else:
            if capture:
                out_lines.append(ln)
    if capture:
        value = "\n".join(out_lines).strip()
        return value if value else None
    return None

def parse_cover_doc(docx_path: Path) -> Tuple[Optional[str], Optional[str], Optional[str]]:
    text = read_docx_text(docx_path)
    big = extract_by_label(text, "封面大标题")
    small = extract_by_label(text, "封面小标题")
    foot = extract_by_label(text, "封面底部文字")
    return big, small, foot

def parse_content_doc(docx_path: Path) -> Tuple[Optional[str], Optional[str], Optional[str]]:
    text = read_docx_text(docx_path)
    title = extract_by_label(text, "笔记标题")
    body = extract_by_label(text, "笔记内容")

    # Tags: look for the last line that contains any '#'
    tags = None
    for ln in reversed(text.splitlines()):
        if "#" in ln:
            tags = " ".join(ln.split())  # normalize whitespace
            break
    return title, body, tags

# ---- Scan root ----
subdirs = [p for p in ROOT.iterdir() if p.is_dir()]
rows = []

def process_one_folder(folder: Path):
    cover_path = folder / "封面描述.docx"
    content_path = folder / "内容.docx"
    if not cover_path.exists() or not content_path.exists():
        return False

    big, small, foot = parse_cover_doc(cover_path)
    title, body, tags = parse_content_doc(content_path)

    # Title limit 20 chars (CJK count as 1 here; Excel side is fine)
    title_short = (title or "").strip()[:20]

    row = {
        "比特窗口序号": "",
        "笔记标题【20字以内】": title_short,
        "笔记正文": (body or "").strip(),
        "笔记标签【多个用空格隔开 #号可有可无】": (tags or "").strip(),
        "作品文件夹": folder.name,
        "添加地点【不添加则留空】": "",
        "定时时间(启用功能必填)": "",
        '"@用户【不@留空 多个用空格隔开】': "",
        "关联群聊": "",
        "挂车商品ID【多个ID用空格隔开】": "",
        "操作状态": "",
        "操作时间": "",
    }
    rows.append(row)
    return True

found_any = False
if subdirs:
    for d in sorted(subdirs):
        ok = process_one_folder(d)
        found_any = found_any or ok
else:
    # No subfolders. Try root files as a single item.
    cover = ROOT / "封面描述.docx"
    content = ROOT / "内容.docx"
    if cover.exists() and content.exists():
        # Simulate a "folder" as the root itself for 作品文件夹
        process_one_folder(ROOT)
        found_any = True

# Build DataFrame and export
columns = [
    "比特窗口序号", "笔记标题【20字以内】", "笔记正文",
    "笔记标签【多个用空格隔开 #号可有可无】", "作品文件夹",
    "添加地点【不添加则留空】", "定时时间(启用功能必填)",
    '"@用户【不@留空 多个用空格隔开】', "关联群聊",
    "挂车商品ID【多个ID用空格隔开】", "操作状态", "操作时间"
]

df = pd.DataFrame(rows, columns=columns)
out_path = ROOT / "发布清单_汇总.xlsx"
df.to_excel(out_path, index=False)

# from caas_jupyter_tools import display_dataframe_to_user

# display_dataframe_to_user("发布清单", df)
print(df)  # 或者你想直接在控制台看结果


print(f"Done. Rows: {len(df)}; Saved to: {out_path}")
