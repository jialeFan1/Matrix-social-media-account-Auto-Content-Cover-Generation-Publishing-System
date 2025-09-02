import re
import shutil
from pathlib import Path

# === 修改为你的实际路径 ===
SRC_ROOT = r"C:\Users\jiale\Desktop\机票A环"  # 原来A环内容xx这些文件夹的位置
DST_ROOT = r"C:\Users\jiale\Desktop\小红书封面图片"    # 现在A0, A1, A2这些短名文件夹的位置
LOG_PATH = r"C:\Users\jiale\Desktop\新建 文本文档.txt"  # 你的日志文本路径

# 匹配日志行
LINE_RE = re.compile(r"\[已移动\]\s+(?P<src>.+?)\s*->\s*(?P<short>.+?)\s*:\s*(?P<fname>.+)$")

def ensure_unique_path(dst: Path) -> Path:
    """避免文件名冲突"""
    if not dst.exists():
        return dst
    stem, suf = dst.stem, dst.suffix
    i = 2
    while True:
        candidate = dst.with_name(f"{stem}_{i}{suf}")
        if not candidate.exists():
            return candidate
        i += 1

def main():
    src_root = Path(SRC_ROOT)
    dst_root = Path(DST_ROOT)
    moved = 0

    for line in Path(LOG_PATH).read_text(encoding="utf-8").splitlines():
        m = LINE_RE.search(line.strip())
        if not m:
            continue
        src_folder_name = m["src"].strip()
        file_name = m["fname"].strip()
        short_name = m["short"].strip()

        # 源文件夹（原本的名字）
        src_folder = src_root / src_folder_name
        src_folder.mkdir(parents=True, exist_ok=True)

        # 原来被放到短名文件夹里，现在取出来
        file_in_dst = dst_root / short_name / file_name
        if not file_in_dst.exists():
            print(f"[跳过] 找不到 {file_in_dst}")
            continue

        # 移回原文件夹
        target_path = ensure_unique_path(src_folder / file_name)
        shutil.move(str(file_in_dst), str(target_path))
        print(f"[已还原] {short_name}/{file_name} -> {src_folder_name}")
        moved += 1

    print(f"✅ 恢复完成，共还原 {moved} 张图片。")

if __name__ == "__main__":
    main()
