import os
import re
import io
import time
import base64
import random
import string
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

import pandas as pd
from openai import OpenAI
from PIL import Image

# ============== 配置区（请填 API Key；模型名按你账号可用情况调整） ==============
API_KEY = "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"
CHAT_MODEL = "gpt-4.1-2025-04-14"   # 你的账号能用哪个就写哪个
IMAGE_MODEL = "gpt-image-1"

openai = OpenAI(api_key=API_KEY)

# 标签池（用于自动补足标签）
TAGS = [
    "#国际机票", "#特价机票", "#廉价机票", "#机票优惠", "#超值出行", "#旅行折扣", "#出国旅行",
    "#商务舱折扣", "#机票省钱", "#省钱出行", "#机票促销", "#航班特价", "#机票票代", "#出国旅行不懂英文怎么办",
    "#票代", "#国际打折机票", "#国际特价机票", "#国际商务舱", "#商务舱优惠", "#打折商务舱",
    "#超低价机票", "#飞行省钱", "#折扣航线", "#环球旅行", "#机票优惠码", "#航空特惠",
    "#国际长途机票", "#多程联程优惠", "#联程机票优惠", "#旅行省钱技巧", "#度假机票特价",
    "#旅行优惠", "#折扣机票票代", "#专业机票代理", "#打折机票", "#特价旅行套餐",
    "#周末旅行特价", "#旅游省钱攻略", "#全球机票特惠", "#航空里程兑换", "#低价出行"
]

def build_tags(all_tags, required=("#国际特价机票", "#机票价格波动", "#航空", "#机票",     "#航班"), total=10):
    req = [t for t in required if t in all_tags]
    pool = [t for t in all_tags if t not in req]
    need = max(0, total - len(req))
    need = min(need, len(pool))
    return " ".join(req + random.sample(pool, need))

# 解析模型一次返回的多条内容（A/C 通用）
BLOCK_PATTERN = (
    r"封面大标题[：:]\s*(.*?)\s*"
    r"封面小标题[：:]\s*(.*?)\s*"
    r"封面底部文字[：:]\s*(.*?)\s*"
    r"笔记标题[：:]\s*(.*?)\s*"
    r"笔记内容[：:]\s*(.*?)(?=\n\s*封面大标题[：:]|\Z)"
)

def parse_blocks(text: str):
    blocks = []
    for m in re.finditer(BLOCK_PATTERN, text, flags=re.S):
        big, small, footer, title, content = m.groups()
        blocks.append({
            "封面大标题": big.strip(),
            "封面小标题": small.strip(),
            "封面底部文字": footer.strip(),
            "笔记标题": title.strip(),
            "笔记内容": content.strip(),
        })
    return blocks

def short_rand(k=4):
    return "".join(random.choices(string.ascii_lowercase, k=k))

def ensure_3_4_and_save(img_bytes: bytes, out_path: str):
    """把图片调成 3:4 比例（竖版），不裁剪只等比拉伸到 1024x1365。"""
    img = Image.open(io.BytesIO(img_bytes))
    img = img.convert("RGB")
    img = img.resize((1024, 1365), Image.LANCZOS)
    img.save(out_path, format="PNG", optimize=True)

def gen_cover_image(big, small, footer) -> bytes:
    """调用图片模型生成封面，返回 PNG 二进制。"""
    # 用 A/C 的封面三行文本组织提示词（可按需润色）
    prompt = (
        f"请以 3:4 竖版比例设计中文小红书风格封面：\n"
        f"主标题：{big}\n"
        f"副标题：{small}\n"
        f"底部文字：{footer}\n\n"
        f"要求：排版醒目、明亮配色、创意但简洁，突出主标题；中文字清晰可读，适合移动端；只生成成品图像。"
    )
    resp = openai.images.generate(
        model=IMAGE_MODEL,
        prompt=prompt,
        size="1024x1365",   # 直接要 3:4
        n=1,
        quality="high"
    )
    data = resp.data[0]
    if getattr(data, "b64_json", None):
        return base64.b64decode(data.b64_json)
    elif getattr(data, "url", None):
        # 兜底：如返回 URL（极少数场景），用 requests 取；为减少依赖，这里直接报错提示换账号策略
        raise RuntimeError("当前返回的是 URL，请改用 b64_json 或自行补 requests 取图。")
    else:
        raise RuntimeError("图片生成失败：无可用字段。")

def ask_chat_blocks(prompt: str, want: int):
    """让 chat 一次返回 want 条，按固定字段输出；解析为 blocks 列表。"""
    guide = (
        f"\n—— 请一次性给我{want}条不同的内容，严格使用以下字段并逐条重复输出：\n"
        f"封面大标题：\n封面小标题：\n封面底部文字：\n笔记标题：\n笔记内容：\n"
    )
    resp = openai.chat.completions.create(
        model=CHAT_MODEL,
        messages=[{"role": "user", "content": prompt + guide}],
        temperature=0.9,
        max_tokens=2000
    )
    text = resp.choices[0].message.content.strip()
    blocks = parse_blocks(text)
    return blocks

def chunk_take(lst, n):
    """从列表头部取 n 个（不够就全取），返回(取出的, 剩余)"""
    take = lst[:n]
    rest = lst[n:]
    return take, rest

EXCEL_COLUMNS = [
    "比特窗口序号", "笔记标题【20字以内】", "笔记正文", "笔记标签【多个用空格隔开 #号可有可无】", "作品文件夹",
    "添加地点【不添加则留空】", "定时时间(启用功能必填)", '"@用户【不@留空 多个用空格隔开】', "关联群聊",
    "挂车商品ID【多个ID用空格隔开】", "操作状态", "操作时间"
]

class UnifiedPublisherUI(tk.Frame):
    def __init__(self, master):
        super().__init__(master)
        master.title("A/C 环一体化内容与封面生成 & Excel 排程器")
        master.geometry("880x720")
        self.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)

        # ---------- 行 0：基础输入 ----------
        row = 0
        tk.Label(self, text="A环/每账号/天发几条：").grid(row=row, column=0, sticky="e")
        self.a_per_day = tk.IntVar(value=2)
        tk.Spinbox(self, from_=0, to=20, textvariable=self.a_per_day, width=6).grid(row=row, column=1, sticky="w")

        tk.Label(self, text="C环/每账号/天发几条：").grid(row=row, column=2, sticky="e")
        self.c_per_day = tk.IntVar(value=3)
        tk.Spinbox(self, from_=0, to=20, textvariable=self.c_per_day, width=6).grid(row=row, column=3, sticky="w")

        tk.Label(self, text="API一次生成几条：").grid(row=row, column=4, sticky="e")
        self.api_batch = tk.IntVar(value=5)
        tk.Spinbox(self, from_=1, to=50, textvariable=self.api_batch, width=6).grid(row=row, column=5, sticky="w")

        # ---------- 行 1：窗口 ID ----------
        row += 1
        tk.Label(self, text="A环账号窗口ID（空格/逗号分隔）：").grid(row=row, column=0, sticky="e")
        self.a_ids_entry = tk.Entry(self, width=50)
        self.a_ids_entry.insert(0, "10 9 8 7 6")
        self.a_ids_entry.grid(row=row, column=1, columnspan=2, sticky="w")

        tk.Label(self, text="C环账号窗口ID（空格/逗号分隔）：").grid(row=row, column=3, sticky="e")
        self.c_ids_entry = tk.Entry(self, width=50)
        self.c_ids_entry.insert(0, "5 4 3 2 1")
        self.c_ids_entry.grid(row=row, column=4, columnspan=2, sticky="w")

        # ---------- 行 2：输出根目录 ----------
        row += 1
        tk.Label(self, text="输出根目录（封面文件夹 + Excel）：").grid(row=row, column=0, sticky="e")
        self.out_dir_var = tk.StringVar()
        tk.Entry(self, textvariable=self.out_dir_var, width=60).grid(row=row, column=1, columnspan=4, sticky="w")
        tk.Button(self, text="选择...", command=self.choose_out_dir).grid(row=row, column=5, sticky="w")

        # ---------- 行 3-6：PROMPT（可留空，运行前粘贴） ----------
        row += 1
        tk.Label(self, text="A环 PROMPT（可留空，运行前粘贴）").grid(row=row, column=0, sticky="w")
        row += 1
        self.prompt_a_text = tk.Text(self, height=8)
        self.prompt_a_text.grid(row=row, column=0, columnspan=6, sticky="nsew", pady=4)

        row += 1
        tk.Label(self, text="C环 PROMPT（可留空，运行前粘贴）").grid(row=row, column=0, sticky="w")
        row += 1
        self.prompt_c_text = tk.Text(self, height=8)
        self.prompt_c_text.grid(row=row, column=0, columnspan=6, sticky="nsew", pady=4)

        # ---------- 行 7：控制 ----------
        row += 1
        self.start_btn = tk.Button(self, text="运行（生成封面+Excel）", command=self.start_run)
        self.start_btn.grid(row=row, column=0, columnspan=6, pady=8)

        # ---------- 行 8：进度 & 日志 ----------
        row += 1
        self.progress = ttk.Progressbar(self, length=800, mode='determinate')
        self.progress.grid(row=row, column=0, columnspan=6, pady=6)
        row += 1
        self.log = tk.Text(self, height=10)
        self.log.grid(row=row, column=0, columnspan=6, sticky="nsew")

        # 伸缩
        self.rowconfigure(row, weight=1)
        self.columnconfigure(4, weight=1)

    # ==== UI 事件 ====
    def choose_out_dir(self):
        path = filedialog.askdirectory(title="选择输出根目录")
        if path:
            self.out_dir_var.set(path)

    def start_run(self):
        out_dir = self.out_dir_var.get().strip()
        if not out_dir:
            messagebox.showwarning("提示", "请先选择输出根目录")
            return

        # 解析 ID
        a_ids = self.parse_ids(self.a_ids_entry.get())
        c_ids = self.parse_ids(self.c_ids_entry.get())
        if not a_ids and not c_ids:
            messagebox.showwarning("提示", "请至少填写一个 A 或 C 的窗口 ID")
            return

        # 读取 PROMPT（你也可以留空，稍后弹提示）
        prompt_a = self.prompt_a_text.get("1.0", tk.END).strip()
        prompt_c = self.prompt_c_text.get("1.0", tk.END).strip()
        if not prompt_a and a_ids:
            if not messagebox.askyesno("提示", "A 环 PROMPT 为空，确定继续吗？"):
                return
        if not prompt_c and c_ids:
            if not messagebox.askyesno("提示", "C 环 PROMPT 为空，确定继续吗？"):
                return

        self.start_btn.config(state=tk.DISABLED)
        self.log.delete("1.0", tk.END)
        t = threading.Thread(target=self.run_pipeline, args=(out_dir, a_ids, c_ids, prompt_a, prompt_c), daemon=True)
        t.start()

    @staticmethod
    def parse_ids(s: str):
        s = s.replace(",", " ").strip()
        return [x for x in s.split() if x.isdigit()]

    # ==== 主流程 ====
    def run_pipeline(self, out_dir, a_ids, c_ids, prompt_a, prompt_c):
        try:
            A_per = self.a_per_day.get()
            C_per = self.c_per_day.get()
            batch_n = self.api_batch.get()

            num_excels = max(A_per, C_per)
            self.log_line(f"计划生成 Excel 数：{num_excels}（A:{A_per} / C:{C_per}）")

            # 需要的总文本数
            need_A = len(a_ids) * A_per
            need_C = len(c_ids) * C_per
            self.log_line(f"A 总需求：{need_A} 条；C 总需求：{need_C} 条")

            # ====== 1）先批量拉 A、C 文案 ======
            blocks_A = []
            blocks_C = []

            def fill_blocks(target_list, need, which, prompt):
                while len(target_list) < need:
                    want = min(batch_n, need - len(target_list))
                    self.log_line(f"[{which}] 向 API 请求 {want} 条...")
                    blks = ask_chat_blocks(prompt or "（此处粘贴你的 PROMPT）", want)
                    if not blks:
                        self.log_line(f"[{which}] 解析失败，本次 0 条；将重试")
                        continue
                    target_list.extend(blks)
                    self.progress.step(want)

            if need_A:
                fill_blocks(blocks_A, need_A, "A", prompt_a)
            if need_C:
                fill_blocks(blocks_C, need_C, "C", prompt_c)

            self.log_line(f"A 实得：{len(blocks_A)} 条；C 实得：{len(blocks_C)} 条")

            # ====== 2）为每条内容生成封面，并建封面文件夹 ======
            # 生成顺序与 Excel 映射一致：先 A，再 C
            cover_info_A = []  # [(win_id, title, body, tags, folder_name)]
            cover_info_C = []

            def make_cover_folder(root, prefix, win_id, block):
                folder_name = f"{prefix}封面{win_id}{short_rand(4)}"
                folder_path = os.path.join(root, folder_name)
                os.makedirs(folder_path, exist_ok=True)

                big = block.get("封面大标题") or "国际机票"
                small = block.get("封面小标题") or "特价优惠"
                foot = block.get("封面底部文字") or "安心出行"
                title = block.get("笔记标题") or "国际机票优惠咨询"
                body = block.get("笔记内容") or "（正文缺失）"
                tags = build_tags(TAGS, required=("#国际特价机票", "#票代"), total=10)

                # 生成封面
                try:
                    img_bytes = gen_cover_image(big, small, foot)
                    out_png = os.path.join(folder_path, "cover.png")
                    ensure_3_4_and_save(img_bytes, out_png)
                except Exception as e:
                    self.log_line(f"[{prefix}-{win_id}] 封面生成失败：{e}")

                return folder_name, title, body, tags

            # 根据“每账号/天发几条”给每个窗口复制槽位（方便映射）
            A_slots = []
            for _ in range(A_per):
                for wid in a_ids:
                    A_slots.append(wid)
            C_slots = []
            for _ in range(C_per):
                for wid in c_ids:
                    C_slots.append(wid)

            # A 封面与条目匹配
            for wid, block in zip(A_slots, blocks_A):
                folder_name, title, body, tags = make_cover_folder(out_dir, "A", wid, block)
                cover_info_A.append((wid, title, body, tags, folder_name))

            # C 封面与条目匹配
            for wid, block in zip(C_slots, blocks_C):
                folder_name, title, body, tags = make_cover_folder(out_dir, "C", wid, block)
                cover_info_C.append((wid, title, body, tags, folder_name))

            # ====== 3）按“天序（第几个 Excel）”分配到 Excel ======
            # 第 k 个 Excel（从 1 开始）：包含（若 k<=A_per）一轮 A 的全部窗口；（若 k<=C_per）一轮 C 的全部窗口
            # 我们在 cover_info_* 中的顺序就是 [轮1的所有窗口][轮2的所有窗口]...
            # 需要按轮切片：
            def slice_by_round(infos, ids, per_round, round_idx):
                """取第 round_idx 轮（1-based）中的该组窗口条目（每窗口 1 条）"""
                if per_round <= 0 or not ids:
                    return []
                start = (round_idx - 1) * len(ids)
                end = start + len(ids)
                return infos[start:end]

            # ====== 4）导出 Excel ======
            for k in range(1, num_excels + 1):
                rows = []

                # A 第 k 轮
                if k <= A_per:
                    batch = slice_by_round(cover_info_A, a_ids, A_per, k)
                    for wid, title, body, tags, folder_name in batch:
                        rows.append({
                            "比特窗口序号": wid,
                            "笔记标题【20字以内】": title[:20],
                            "笔记正文": body,
                            "笔记标签【多个用空格隔开 #号可有可无】": tags,
                            "作品文件夹": folder_name,
                            "添加地点【不添加则留空】": "",
                            "定时时间(启用功能必填)": "",
                            '"@用户【不@留空 多个用空格隔开】': "",
                            "关联群聊": "",
                            "挂车商品ID【多个ID用空格隔开】": "",
                            "操作状态": "",
                            "操作时间": "",
                        })

                # C 第 k 轮
                if k <= C_per:
                    batch = slice_by_round(cover_info_C, c_ids, C_per, k)
                    for wid, title, body, tags, folder_name in batch:
                        rows.append({
                            "比特窗口序号": wid,
                            "笔记标题【20字以内】": title[:20],
                            "笔记正文": body,
                            "笔记标签【多个用空格隔开 #号可有可无】": tags,
                            "作品文件夹": folder_name,
                            "添加地点【不添加则留空】": "",
                            "定时时间(启用功能必填)": "",
                            '"@用户【不@留空 多个用空格隔开】': "",
                            "关联群聊": "",
                            "挂车商品ID【多个ID用空格隔开】": "",
                            "操作状态": "",
                            "操作时间": "",
                        })

                # 保存
                df = pd.DataFrame(rows, columns=EXCEL_COLUMNS)
                out_xlsx = os.path.join(out_dir, f"发布清单_{k}.xlsx")
                df.to_excel(out_xlsx, index=False)
                self.log_line(f"已输出：{out_xlsx}")

            messagebox.showinfo("完成", f"全部完成！共输出 {num_excels} 个 Excel。")
        except Exception as e:
            messagebox.showerror("错误", str(e))
        finally:
            self.start_btn.config(state=tk.NORMAL)

    def log_line(self, msg):
        self.log.insert(tk.END, msg + "\n")
        self.log.see(tk.END)


if __name__ == "__main__":
    root = tk.Tk()
    app = UnifiedPublisherUI(root)
    root.mainloop()
