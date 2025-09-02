import os
import time
import re
import requests
import threading
from urllib.parse import urlparse, unquote
from pathlib import PurePosixPath
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import base64
import openai
import docx2txt

# ← 请在环境变量中设置 OPENAI_API_KEY，否则使用回退 Key
API_KEY = "yourkey"
openai.api_key = API_KEY

SIZE = "1024x1024"
MAX_PROMPT_LEN = 1000
# 一分钟最多 5 张
RATE_LIMIT = 5
RATE_PERIOD = 60  # 秒

selected_doc_files = []
selected_doc_basenames = set()
selected_txt_files = []
selected_txt_basenames = set()
progress_bars = {}
pf_frames = {}

root = tk.Tk()
root.title("烁欣科技 - 头像批量生成工具")
root.configure(bg="#1e1e1e")
root.geometry("700x900")
root.resizable(True, True)

style = ttk.Style()
style.theme_use("default")
style.configure(
    "blue.Horizontal.TProgressbar",
    troughcolor="#444444",
    background="#4c9aff",
    thickness=8
)

title_label = tk.Label(
    root,
    text="烁欣科技 头像批量生成工具",
    bg="#1e1e1e",
    fg="#ffffff",
    font=("Arial", 22, "bold")
)
title_label.pack(pady=(20, 10))

tip_label = tk.Label(
    root,
    text="分别选择相同数量的 Word 文档（包含“昵称&简介”）和 TXT 文件；\n"
         "TXT 中提取“公司/产品详情：”到“赛道：”区段，Word 分页生成头像。",
    bg="#1e1e1e",
    fg="#bbbbbb",
    font=("Arial", 10),
    justify="center"
)
tip_label.pack(pady=(0, 10))

doc_list_label = tk.Label(
    root,
    text="已选 Word 文档：",
    bg="#1e1e1e",
    fg="#ffffff",
    font=("Arial", 12)
)
doc_list_label.pack(anchor="w", padx=20)
doc_frame = tk.Frame(root, bg="#2e2e2e")
doc_frame.pack(fill=tk.X, padx=20)
doc_listbox = tk.Listbox(
    doc_frame,
    bg="#333333",
    fg="#eeeeee",
    height=4,
    font=("Consolas", 11)
)
doc_listbox.pack(side=tk.LEFT, fill=tk.X, expand=True)

txt_list_label = tk.Label(
    root,
    text="已选 TXT 文件：",
    bg="#1e1e1e",
    fg="#ffffff",
    font=("Arial", 12)
)
txt_list_label.pack(anchor="w", padx=20, pady=(10, 0))
file_frame = tk.Frame(root, bg="#2e2e2e")
file_frame.pack(fill=tk.X, padx=20)
file_listbox = tk.Listbox(
    file_frame,
    bg="#333333",
    fg="#eeeeee",
    height=4,
    font=("Consolas", 11)
)
file_listbox.pack(side=tk.LEFT, fill=tk.X, expand=True)

ctrl_frame = tk.Frame(root, bg="#1e1e1e")
ctrl_frame.pack(pady=15)

select_doc_btn = tk.Button(
    ctrl_frame,
    text="选择 Word 文档",
    font=("Arial", 12),
    bg="#ffcc00",
    fg="black",
    bd=0,
    padx=15,
    pady=8,
    command=lambda: select_doc_files()
)
select_doc_btn.grid(row=0, column=0, padx=5, pady=2)
delete_doc_btn = tk.Button(
    ctrl_frame,
    text="删除选中文档",
    state=tk.DISABLED,
    font=("Arial", 12),
    bg="#dc3545",
    fg="white",
    bd=0,
    padx=15,
    pady=8,
    command=lambda: delete_selected_doc()
)
delete_doc_btn.grid(row=0, column=1, padx=5, pady=2)

select_txt_btn = tk.Button(
    ctrl_frame,
    text="选择 TXT 文件",
    font=("Arial", 12),
    bg="#4c9aff",
    fg="white",
    bd=0,
    padx=15,
    pady=8,
    command=lambda: select_txt_files()
)
select_txt_btn.grid(row=1, column=0, padx=5, pady=2)
delete_txt_btn = tk.Button(
    ctrl_frame,
    text="删除选中文件",
    state=tk.DISABLED,
    font=("Arial", 12),
    bg="#dc3545",
    fg="white",
    bd=0,
    padx=15,
    pady=8,
    command=lambda: delete_selected_txt()
)
delete_txt_btn.grid(row=1, column=1, padx=5, pady=2)

process_btn = tk.Button(
    ctrl_frame,
    text="开始生成",
    state=tk.DISABLED,
    font=("Arial", 12),
    bg="#28a745",
    fg="white",
    bd=0,
    padx=15,
    pady=8,
    command=lambda: start_processing()
)
process_btn.grid(row=0, column=2, rowspan=2, padx=10)

log_text = tk.Text(
    root,
    height=14,
    bg="#2a2a2a",
    fg="#dcdcdc",
    font=("Consolas", 10),
    bd=0
)
log_text.pack(fill=tk.BOTH, expand=True, padx=20, pady=10)

status_label = tk.Label(
    root,
    text="",
    bg="#1e1e1e",
    fg="#ffffff",
    font=("Arial", 14)
)
status_label.pack(pady=(0, 10))

footer = tk.Label(
    root,
    text="© 烁欣科技",
    bg="#1e1e1e",
    fg="#555555",
    font=("Arial", 9)
)
footer.pack(side=tk.BOTTOM, pady=5)


def select_doc_files():
    global selected_doc_files, selected_doc_basenames
    paths = filedialog.askopenfilenames(
        title="选择 Word 文档",
        filetypes=[("Word Documents", "*.docx")],
        initialdir=os.path.expanduser("~/Desktop")
    )
    for path in paths:
        base = os.path.basename(path)
        if "昵称&简介" not in base:
            messagebox.showwarning("命名错误", f"Word 文件名必须包含“昵称&简介”：{base}")
            continue
        if base in selected_doc_basenames:
            messagebox.showwarning("文件重复", f"文档已在列表: {base}")
            continue
        selected_doc_basenames.add(base)
        selected_doc_files.append(path)
        doc_listbox.insert(tk.END, base)
    delete_doc_btn.config(state=tk.NORMAL if selected_doc_files else tk.DISABLED)
    _refresh_process_button_state()


def delete_selected_doc():
    sel = doc_listbox.curselection()
    if not sel:
        return
    idx = sel[0]
    base = doc_listbox.get(idx)
    for path in selected_doc_files:
        if os.path.basename(path) == base:
            selected_doc_files.remove(path)
            selected_doc_basenames.remove(base)
            break
    doc_listbox.delete(idx)
    delete_doc_btn.config(state=tk.NORMAL if selected_doc_files else tk.DISABLED)
    _refresh_process_button_state()


def select_txt_files():
    global selected_txt_files, selected_txt_basenames
    paths = filedialog.askopenfilenames(
        title="选择 TXT 文件",
        filetypes=[("Text Files", "*.txt")],
        initialdir=os.path.expanduser("~/Desktop")
    )
    for path in paths:
        base = os.path.basename(path)
        name = os.path.splitext(base)[0]
        if "_" not in name or not name.startswith("S"):
            messagebox.showwarning(
                "文件名错误",
                'TXT 文件名必须形如“S<Key>_矩阵运营规划.txt”'
            )
            continue
        if base in selected_txt_basenames:
            messagebox.showwarning("文件重复", f"TXT 文件已在列表: {base}")
            continue
        selected_txt_basenames.add(base)
        selected_txt_files.append(path)
        file_listbox.insert(tk.END, base)

        pf_frame = tk.Frame(file_frame, bg="#2e2e2e")
        pf_frame.pack(fill=tk.X, pady=2)
        pf_bar = ttk.Progressbar(
            pf_frame,
            style="blue.Horizontal.TProgressbar",
            orient="horizontal",
            length=300,
            mode="determinate"
        )
        pf_bar.pack(side=tk.RIGHT, padx=10)
        progress_bars[path] = pf_bar
        pf_frames[path] = pf_frame

    delete_txt_btn.config(state=tk.NORMAL if selected_txt_files else tk.DISABLED)
    _refresh_process_button_state()


def delete_selected_txt():
    sel = file_listbox.curselection()
    if not sel:
        return
    idx = sel[0]
    base = file_listbox.get(idx)
    for path in selected_txt_files:
        if os.path.basename(path) == base:
            selected_txt_files.remove(path)
            selected_txt_basenames.remove(base)
            progress_bars[path].destroy()
            del progress_bars[path]
            pf_frames[path].destroy()
            del pf_frames[path]
            break
    file_listbox.delete(idx)
    delete_txt_btn.config(state=tk.NORMAL if selected_txt_files else tk.DISABLED)
    _refresh_process_button_state()


def _refresh_process_button_state():
    ok = (len(selected_doc_files) == len(selected_txt_files) > 0)
    process_btn.config(state=tk.NORMAL if ok else tk.DISABLED)


def extract_pages(doc_path):
    try:
        text = docx2txt.process(doc_path)
        pages = [p.strip() for p in text.split("\f") if p.strip()]
        return pages
    except Exception:
        return []


def extract_segment(txt, start, end):
    s = txt.find(start)
    e = txt.find(end, s + len(start))
    if s != -1 and e != -1:
        return txt[s + len(start):e].strip()
    return ""


def extract_account_count(txt):
    lines = txt.splitlines()
    for i, line in enumerate(lines):
        if line.strip().startswith("账号数量："):
            if i + 1 < len(lines):
                try:
                    return int(lines[i + 1].strip())
                except ValueError:
                    return 1
    return 1


def run_processing():
    root.after(0, lambda: select_txt_btn.config(state=tk.DISABLED))
    root.after(0, lambda: select_doc_btn.config(state=tk.DISABLED))
    root.after(0, lambda: delete_txt_btn.config(state=tk.DISABLED))
    root.after(0, lambda: delete_doc_btn.config(state=tk.DISABLED))
    root.after(0, lambda: process_btn.config(state=tk.DISABLED))
    root.after(0, lambda: tip_label.config(text="处理中，请勿关闭窗口…"))

    def key_from_txt(path):
        name = os.path.splitext(os.path.basename(path))[0]
        return name[1:name.find("_")]

    def key_from_doc(path):
        name = os.path.splitext(os.path.basename(path))[0]
        return name.split("_")[0]

    txt_map = {key_from_txt(p): p for p in selected_txt_files}
    doc_map = {key_from_doc(p): p for p in selected_doc_files}
    missing = set(txt_map) ^ set(doc_map)
    if missing:
        messagebox.showerror("匹配错误", f"以下Key未匹配：{', '.join(missing)}")
        return

    overall_start = time.time()
    for key in sorted(txt_map):
        txt_path = txt_map[key]
        doc_path = doc_map[key]
        root.after(0, lambda k=key: status_label.config(text=f"处理 Key：{k}"))
        start = time.time()

        txt_full = open(txt_path, "r", encoding="utf-8").read()
        segment = extract_segment(txt_full, "公司/产品详情：", "赛道：")
        account_count = extract_account_count(txt_full)
        pages = extract_pages(doc_path)

        process_pair(
            key, segment, pages, account_count,
            lambda msg: root.after(0, lambda m=msg: log_text.insert(tk.END, m + "\n")),
            progress_bars[txt_path]
        )

        elapsed = time.time() - start
        root.after(0, lambda e=elapsed, k=key: status_label.config(
            text=f"{k} 完成，耗时 {e:.2f} 秒"
        ))

    total_elapsed = time.time() - overall_start
    root.after(0, lambda: status_label.config(
        text=f"全部完成 🎉  总耗时：{total_elapsed:.2f} 秒"
    ))
    root.after(0, lambda: select_txt_btn.config(state=tk.NORMAL))
    root.after(0, lambda: select_doc_btn.config(state=tk.NORMAL))
    root.after(0, lambda: delete_txt_btn.config(state=tk.NORMAL if selected_txt_files else tk.DISABLED))
    root.after(0, lambda: delete_doc_btn.config(state=tk.NORMAL if selected_doc_files else tk.DISABLED))
    root.after(0, lambda: process_btn.config(state=tk.NORMAL))
    root.after(0, lambda: tip_label.config(
        text="分别选择相同数量的 Word 文档（包含“昵称&简介”）和 TXT 文件；\n"
             "TXT 中提取“公司/产品详情：”到“赛道：”区段，Word 分页生成头像。"
    ))


def process_pair(key, segment, pages, account_count, log_func, progress):
    # 固定窗口限流逻辑
    window_start = time.time()
    req_count = 0

    total_images = len(pages) * account_count
    progress.config(maximum=total_images, value=0)

    out_dir = os.path.dirname(next(iter(selected_txt_files)))
    folder = os.path.join(out_dir, f"{key}头像")
    os.makedirs(folder, exist_ok=True)
    log_func(f"开始生成 {total_images} 张头像（Key={key}）…")

    for idx, page_text in enumerate(pages, start=1):
        generated_page = 0
        while generated_page < account_count:
            # 达到上限则等待当前窗口结束
            if req_count >= RATE_LIMIT:
                elapsed = time.time() - window_start
                if elapsed < RATE_PERIOD:
                    wait = RATE_PERIOD - elapsed
                    log_func(f"已达速率上限，等待 {wait:.1f} 秒…")
                    time.sleep(wait)
                window_start = time.time()
                req_count = 0

            to_gen = min(account_count - generated_page, RATE_LIMIT - req_count)
            log_func(f"第 {idx} 循环，本循环将生成 {to_gen} 张… 剩余头像会在下一循环生成")
            prompt = (
                    "请根据以下内容生成图片，用作小红书头像，图片内不要带有任何文字，图片要大气，不浮夸，有记忆点，"
                    "风格根据公司类型来设定，风格不要死板，卡通，油画，写实，等等都可以，不要总是用同一种风格，"
                    "图片内不要带有任何文字，：\n"
                    + page_text + "\n\n" + segment
            )
            if len(prompt) > MAX_PROMPT_LEN:
                prompt = prompt[:MAX_PROMPT_LEN]

            try:
                resp = openai.images.generate(
                    model="gpt-image-1",
                    prompt=prompt,
                    size=SIZE,
                    n=to_gen,
                    quality="medium"
                )
            except Exception as e:
                log_func(f"API 调用失败：{e}")
                return

            for j, data in enumerate(resp.data, start=1):
                suffix = ".png"
                if getattr(data, "url", None):
                    url = data.url
                    suffix = PurePosixPath(unquote(urlparse(url).path)).suffix or ".png"
                    img_data = requests.get(url).content
                elif getattr(data, "b64_json", None):
                    img_data = base64.b64decode(data.b64_json)
                else:
                    log_func(f"第 {idx} 页 第 {j} 张：既无 URL 也无 b64_json，跳过")
                    continue

                out_name = f"{key}头像{idx}_{generated_page + j}{suffix}"
                with open(os.path.join(folder, out_name), "wb") as imgf:
                    imgf.write(img_data)
                progress.step(1)

            # 更新计数
            req_count += to_gen
            generated_page += to_gen

    log_func(f"{key} 头像生成完毕，保存在：{folder}")


def start_processing():
    if not (len(selected_doc_files) == len(selected_txt_files) > 0):
        return
    threading.Thread(target=run_processing, daemon=True).start()


if __name__ == "__main__":
    root.mainloop()
