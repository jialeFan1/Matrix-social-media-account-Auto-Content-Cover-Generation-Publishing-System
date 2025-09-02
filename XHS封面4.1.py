import os
import threading
import time
import requests
import base64
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from openai import OpenAI
from openpyxl import load_workbook
from PIL import Image  # 新增：用于调整图片比例

# ————— 填入你的 OpenAI API Key —————
API_KEY = "yourkey"
openai = OpenAI(api_key=API_KEY)

class CoverGeneratorApp:
    def __init__(self, master):
        self.master = master
        master.title("小红书爆款封面生成工具")
        master.geometry("1024x1024")

        tk.Button(master, text="选择 Excel 文件", command=self.select_file).pack(pady=10)
        self.file_label = tk.Label(master, text="尚未选择文件")
        self.file_label.pack()

        self.progress = ttk.Progressbar(master, length=500, mode='determinate')
        self.progress.pack(pady=10)

        self.start_btn = tk.Button(master, text="开始生成封面", state=tk.DISABLED, command=self.start_generation)
        self.start_btn.pack(pady=10)

        self.log_text = tk.Text(master, height=10)
        self.log_text.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)

        self.excel_path = None

    def select_file(self):
        path = filedialog.askopenfilename(
            title="选择 Excel 文件",
            filetypes=[("Excel Files", "*.xlsx;*.xls")],
            initialdir=os.path.expanduser("~")
        )
        if path:
            self.excel_path = path
            self.file_label.config(text=os.path.basename(path))
            self.start_btn.config(state=tk.NORMAL)

    def start_generation(self):
        self.select_btn_state(False)
        self.log_text.delete(1.0, tk.END)
        threading.Thread(target=self.generate_covers, daemon=True).start()

    def select_btn_state(self, enabled: bool):
        state = tk.NORMAL if enabled else tk.DISABLED
        # 假设第一个按钮就是“选择”
        self.master.children['!button'].config(state=state)
        self.start_btn.config(state=state)

    def generate_covers(self):
        try:
            wb = load_workbook(self.excel_path)
            ws = wb.active
            headers = [c.value for c in ws[1]]
            idx = {h: i for i, h in enumerate(headers)}

            total = ws.max_row - 1
            self.progress['maximum'] = total
            count = 0

            window_start = time.time()
            req_count = 0

            for row in ws.iter_rows(min_row=2, values_only=True):
                # 速率限制：5 次/分钟
                if req_count >= 5:
                    elapsed = time.time() - window_start
                    if elapsed < 60:
                        wait_sec = 60 - int(elapsed)
                        self.log(f"已达速率上限，等待 {wait_sec} 秒……")
                        time.sleep(wait_sec)
                    window_start = time.time()
                    req_count = 0

                # 读取字段
                big    = row[idx.get("封面大标题", -1)] or ""
                small  = row[idx.get("封面小标题", -1)] or ""
                footer = row[idx.get("封面底部文字", -1)] or ""
                folder = row[idx.get("作品文件夹", -1)] or ""
                folder = str(folder).strip()

                self.log(f"[{folder}] 请求中…")
                prompt = (
                    f"主标题：{big}\n"
                    f"副标题：{small}\n"
                    f"底部文字：{footer}\n"
                    "请根据以上内容，生成一张小红书爆款封面，色调要协调，使用爆款排版，突出该突出的标题，（宽度：高度比例为3:4）文字大小要注意不要超过图片范围，简体中文，整体要有创意："
                )

                resp = openai.images.generate(
                    model="gpt-image-1",
                    prompt=prompt,
                    size="auto",
                    n=1,
                    quality="high"
                )
                req_count += 1

                # 确定保存路径
                out_dir = os.path.join(os.path.dirname(self.excel_path), folder)
                os.makedirs(out_dir, exist_ok=True)
                out_file = os.path.join(out_dir, "cover.png")

                data = resp.data[0]
                # 优先尝试 URL（如果模型未来支持）
                if getattr(data, "url", None):
                    img = requests.get(data.url).content
                    with open(out_file, "wb") as f:
                        f.write(img)
                    self.log(f"已保存(URL)：{out_file}")
                # 再尝试 Base64
                elif getattr(data, "b64_json", None):
                    img = base64.b64decode(data.b64_json)
                    with open(out_file, "wb") as f:
                        f.write(img)
                    self.log(f"已保存(Base64)：{out_file}")
                else:
                    self.log(f"[{folder}] 生成失败：无 URL 也无 Base64。")
                    continue

                # ————— 新增：强制调整为 3:4 宽高比例 —————
                try:
                    img_obj = Image.open(out_file)
                    w, h = img_obj.size
                    # 保持宽度不变，调整高度为宽度的 4/3 倍
                    new_h = int(w * 4 / 3)
                    img_obj = img_obj.resize((w, new_h), Image.LANCZOS)
                    img_obj.save(out_file)
                    self.log(f"已调整为3:4比例：{out_file}")
                except Exception as e:
                    self.log(f"调整比例失败：{e}")

                count += 1
                self.progress['value'] = count

            self.log("全部封面生成完成 🎉")
        except Exception as e:
            messagebox.showerror("错误", str(e))
        finally:
            self.select_btn_state(True)

    def log(self, msg: str):
        self.log_text.insert(tk.END, msg + "\n")
        self.log_text.see(tk.END)

if __name__ == "__main__":
    root = tk.Tk()
    app = CoverGeneratorApp(root)
    root.mainloop()
