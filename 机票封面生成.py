import os
import threading
import time
import requests
import base64
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from openai import OpenAI
from docx import Document
from PIL import Image

# ————— 填入你的 OpenAI API Key —————
API_KEY = "yourkey"
openai = OpenAI(api_key=API_KEY)

class CoverFromDescriptionApp:
    def __init__(self, master):
        self.master = master
        master.title("批量生成小红书封面工具")
        master.geometry("600x400")

        # 选择输入根目录
        tk.Button(master, text="选择根文件夹", command=self.select_root).pack(pady=8)
        self.root_label = tk.Label(master, text="尚未选择根文件夹")
        self.root_label.pack()

        # 开始生成按钮
        self.start_btn = tk.Button(master, text="开始生成封面", state=tk.DISABLED, command=self.start_generation)
        self.start_btn.pack(pady=8)

        # 进度条
        self.progress = ttk.Progressbar(master, length=400, mode='determinate')
        self.progress.pack(pady=8)

        # 日志
        self.log_text = tk.Text(master, height=10)
        self.log_text.pack(fill=tk.BOTH, expand=True, padx=10, pady=8)

        self.root_dir = None

    def select_root(self):
        path = filedialog.askdirectory(title="选择父文件夹")
        if path:
            self.root_dir = path
            self.root_label.config(text=os.path.basename(path))
            self.start_btn.config(state=tk.NORMAL)

    def start_generation(self):
        self.start_btn.config(state=tk.DISABLED)
        self.log_text.delete(1.0, tk.END)
        threading.Thread(target=self.process_folders, daemon=True).start()

    def process_folders(self):
        try:
            # 获取并排序子文件夹
            subdirs = sorted([
                d for d in os.listdir(self.root_dir)
                if os.path.isdir(os.path.join(self.root_dir, d))
            ])
            total = len(subdirs)
            self.progress['maximum'] = total
            count = 0

            window_start = time.time()
            req_count = 0

            for sub in subdirs:
                folder = os.path.join(self.root_dir, sub)
                desc_path = os.path.join(folder, '封面描述.docx')
                if not os.path.exists(desc_path):
                    self.log(f"[{sub}] 未找到封面描述.docx，跳过")
                    count += 1
                    self.progress['value'] = count
                    continue

                # 速率限制：5 次/分钟
                if req_count >= 5:
                    elapsed = time.time() - window_start
                    if elapsed < 60:
                        wait_sec = 60 - int(elapsed)
                        self.log(f"速率上限，等待 {wait_sec} 秒...")
                        time.sleep(wait_sec)
                    window_start = time.time()
                    req_count = 0

                # 读取描述文档字段
                doc = Document(desc_path)
                texts = [p.text.strip() for p in doc.paragraphs if p.text.strip()]
                big = texts[1] if len(texts) > 1 else ''
                small = texts[3] if len(texts) > 3 else ''
                footer = texts[5] if len(texts) > 5 else ''

                self.log(f"[{sub}] 生成封面：{big} | {small} | {footer}")

                # 构造 prompt
                prompt = (
                    f"主标题：{big}\n副标题：{small}\n底部文字：{footer}\n"
                    "生成小红书爆款封面，有创意，大气，稍微简洁一些，可以看情况加上表情符号等元素"
                    "色调要协调，使用爆款排版，突出该突出的标题！（宽度：高度比例为3:4）文字大小要注意不要超过图片范围，"
                    "简体中文，整体要有创意，吸引目光，浅色亮色调为主。"
                )

                # 调用图像生成
                resp = openai.images.generate(
                    model="gpt-image-1",
                    prompt=prompt,
                    size="auto",
                    n=1,
                    quality="high"
                )
                req_count += 1

                data = resp.data[0]
                out_file = os.path.join(folder, 'cover.png')
                if getattr(data, 'url', None):
                    img = requests.get(data.url).content
                    with open(out_file, 'wb') as f:
                        f.write(img)
                    self.log(f"[{sub}] 已保存(URL)：{out_file}")
                elif getattr(data, 'b64_json', None):
                    img = base64.b64decode(data.b64_json)
                    with open(out_file, 'wb') as f:
                        f.write(img)
                    self.log(f"[{sub}] 已保存(Base64)：{out_file}")
                else:
                    self.log(f"[{sub}] 生成失败：无URL或Base64")
                    count += 1
                    self.progress['value'] = count
                    continue

                # 调整比例为3:4
                try:
                    img_obj = Image.open(out_file)
                    w, _ = img_obj.size
                    new_h = int(w * 4 / 3)
                    img_obj = img_obj.resize((w, new_h), Image.LANCZOS)
                    img_obj.save(out_file)
                    self.log(f"[{sub}] 已调整为3:4比例：{out_file}")
                except Exception as e:
                    self.log(f"[{sub}] 调整比例失败：{e}")

                count += 1
                self.progress['value'] = count

            self.log("全部封面生成完成 🎉")
        except Exception as e:
            messagebox.showerror("错误", str(e))
        finally:
            self.start_btn.config(state=tk.NORMAL)

    def log(self, msg: str):
        self.log_text.insert(tk.END, msg + "\n")
        self.log_text.see(tk.END)

if __name__ == "__main__":
    root = tk.Tk()
    app = CoverFromDescriptionApp(root)
    root.mainloop()
