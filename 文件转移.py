import re
import csv
import shutil
from pathlib import Path
from datetime import datetime

# ========== 配置（改成你的实际路径）==========
SRC_ROOT = r"C:\Users\jiale\Desktop\机票C环"  # 源大文件夹（包含很多小文件夹，每个里有图片）
DST_ROOT = r"C:\Users\jiale\Desktop\小红书封面图片"    # 目标大文件夹（会在里面新建 A5、A50 等小文件夹）
# 识别为图片的扩展名（可按需增减）
IMAGE_EXTS = {".jpg", ".jpeg", ".png", ".gif", ".bmp", ".webp", ".tiff"}
# ===========================================

# 解析短名：首字母 + 末尾数字（例：A环内容50 -> A50；A环内容5 -> A5）
# 若不匹配（没有数字），则退化为“首字符 + 末字符”（尽量避免意外）
SHORTNAME_RE = re.compile(r"^\s*([A-Za-z])[^0-9]*(\d+)\s*$")

def short_name_from_folder(folder_name: str) -> str:
    name = folder_name.strip()
    if not name:
        return "_empty_"
    m = SHORTNAME_RE.match(name)
    if m:
        return f"{m.group(1)}{m.group(2)}"
    # 兜底：首尾字符
    return name if len(name) == 1 else f"{name[0]}{name[-1]}"

def ensure_unique_path(dst_path: Path) -> Path:
    """若目标已存在同名文件，自动添加 _2、_3… 后缀，避免覆盖。"""
    if not dst_path.exists():
        return dst_path
    stem, suf = dst_path.stem, dst_path.suffix
    i = 2
    while True:
        cand = dst_path.with_name(f"{stem}_{i}{suf}")
        if not cand.exists():
            return cand
        i += 1

def iter_images(folder: Path):
    """枚举文件夹里的图片文件（只看当前层，不递归）。"""
    for p in folder.iterdir():
        if p.is_file() and p.suffix.lower() in IMAGE_EXTS:
            yield p

def main():
    src_root = Path(SRC_ROOT)
    dst_root = Path(DST_ROOT)
    if not src_root.exists():
        raise FileNotFoundError(f"源路径不存在：{src_root}")
    dst_root.mkdir(parents=True, exist_ok=True)

    log_path = dst_root / "copy_log.csv"
    copied_count = 0
    folders_count = 0

    with log_path.open("w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        writer.writerow(["timestamp", "src_folder", "dst_folder", "src_image", "dst_image"])

        # 仅遍历源大文件夹的“直接子文件夹”
        for subdir in sorted([p for p in src_root.iterdir() if p.is_dir()], key=lambda x: x.name):
            folders_count += 1
            short = short_name_from_folder(subdir.name)
            target_dir = dst_root / short
            target_dir.mkdir(parents=True, exist_ok=True)

            for img in iter_images(subdir):
                target_file = ensure_unique_path(target_dir / img.name)
                shutil.copy2(img, target_file)  # 复制（保留元数据）
                writer.writerow([
                    datetime.now().isoformat(timespec="seconds"),
                    subdir.name, target_dir.name,
                    str(img), str(target_file)
                ])
                print(f"[已复制] {subdir.name} -> {target_dir.name} : {target_file.name}")
                copied_count += 1

    print(f"\n✅ 完成：处理文件夹 {folders_count} 个，复制图片 {copied_count} 张。")
    print(f"📄 日志已写入：{log_path}")

if __name__ == "__main__":
    main()
