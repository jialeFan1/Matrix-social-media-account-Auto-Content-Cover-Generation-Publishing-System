import os
import threading
import random
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from openai import OpenAI
from docx import Document
import re

# ————— 填入你的 OpenAI API Key —————
API_KEY = "yourkey"
openai = OpenAI(api_key=API_KEY)

PROMPT = """我是一名需要国际旅行的游客，我看很多人都可以买到超级实惠的国际商务，价格很低 但我不知道靠不靠谱，我看官网价格都很高，我不是在推荐，我是在询问！
我应该怎么发帖询问？ 
笔记标题要有关于国际机票等等的关键词，语气正常一些，但是要吸引有同样困惑的朋友进来，标题不超过20字，封面大标题（10个字以内）/小标题（16字以内）/底部文字（12字以内）
笔记内容不是一串问题，是真人讲故事叙述，不需要有像写文章一样 稍微有点语法错误都可以 稍微正常一些 这样就可以：✈️ 最近在准备一次出国旅行，本来打算去官网看机票，结果商务舱价格直接劝退，动辄好几万。
但是这两周刷小红书，看到不少人分享国际商务舱几折票，甚至三折就能躺平飞。说实话，我以前从来没买过这种特价机票，也不懂里面的门道。
官网价格和他们说的价格差这么多吗？能不能正常值机？
我英语也不太好，以前都是跟团出国，这次想自己安排旅行，但又怕花了钱出问题，所以一直在犹豫。
有没有靠谱的渠道，不一定是最便宜也行。有没有人知道的🙏
笔记内容语气正常，是真心发问，（我还没有买过），然后结尾是礼貌请求大家分享经验或解答等 总之结尾一定是礼貌求帮助或解答，但是不要这种：求求呀家人们！！或者这种新手求救！！！不要这种很夸张的，正常礼貌发问就可以。
不要用敏感词汇！！！！！！！
也不要任何多余的说明 只返回以下示例中的格式内容

例子1：
封面大标题：
想出国玩
封面小标题：
票代靠谱吗
封面底部文字：
为什么这么便宜
笔记标题：
打折机票票是真的吗？求靠谱的票代！！（😭）
笔记内容：
有没有人知道有靠谱的票代，最近想出国玩玩， 想有点飞行体验，但看票价也太贵了吧！！

例子2：
封面大标题：
便宜商务舱哪儿找？
封面小标题：
折扣是真的吗？
封面底部文字：
票代靠谱吗？
笔记标题：
第一次出国想试商务舱，价格太吓人了！（😭）
笔记内容：
我平时工作太忙，常常听同事说“商务舱真的舒适”，这次想趁着年底去欧洲走走。本来在官网上一看，巴黎往返商务舱就要 8 万多，超出预算好几倍😱。
翻xhs的时候，看到有人分享只花 2 万多就拿到同样那趟航线的商务票，但我根本不懂“隐藏折扣”是怎样操作，也担心会不会买到假票或者中介跑路。
有没有人也是第一次尝试这种超低价渠道？要注意什么吗？毕竟也不是小数目，求大家分享一下～

例子3：
封面大标题：
0.25 折商务舱到底在哪？
封面小标题：
想省钱又怕受骗
封面底部文字：
求推荐
笔记标题：
想找商务舱，有没有人了解哪里合适？😢
笔记内容：
我平常出差走经济舱都腰酸背痛，这回想体验一下商务舱，也算给自己放个假。刚开始根本不知道票代和隐藏舱位是啥，结果一搜就被各种“低价”刷屏。
但是我没买过，这说实话也不是小数目，
所以先在这里请教大家，这个东西靠谱吗，跪谢所有热心回答～


例子：✈️ 最近在准备一次出国旅行，本来打算去官网看机票，结果商务舱价格直接劝退，动辄好几万。
但是这两周刷小红书，看到不少人分享国际商务舱几折票，甚至三折就能躺平飞。说实话，我以前从来没买过这种特价机票，也不懂里面的门道。
官网价格和他们说的价格差这么多吗？能不能正常值机？
我英语也不太好，以前都是跟团出国，这次想自己安排旅行，但又怕花了钱出问题，所以一直在犹豫。
有没有靠谱的渠道，不一定是最便宜也行。有没有人知道的🙏

以上示例只参考
以上所有内容可以参考 但你要有自己的输出，动脑子
封面里的文字要打痛点 直击痛点 或者直击冲击
封面大标题 小标题 底部文字尽量都稍微简短一些，但你看情况来
比如：想出去玩
但机票太贵
票代靠谱吗？

"""

# 预设标签列表
TAGS = [
    "#国际机票", "#特价机票", "#廉价机票", "#机票优惠", "#超值出行", "#旅行折扣",
    "#商务舱折扣", "#机票省钱", "#省钱出行", "#机票促销", "#航班特价", "#机票票代",
    "#票代", "#国际打折机票", "#国际特价机票", "#国际商务舱", "#商务舱优惠", "#打折商务舱",
    "#超低价机票", "#飞行省钱", "#折扣航线", "#环球旅行", "#机票优惠码", "#航空特惠",
    "#国际长途机票", "#多程联程优惠", "#联程机票优惠", "#旅行省钱技巧", "#度假机票特价",
    "#旅行优惠", "#折扣机票票代", "#专业机票代理", "#打折机票", "#特价旅行套餐",
    "#周末旅行特价", "#旅游省钱攻略", "#全球机票特惠", "#航空里程兑换", "#低价出行"
]

# 固定标签生成函数
def build_tags(all_tags, required=("#国际特价机票", "#票代"), total=10):
    required = [t for t in required if t in all_tags]
    pool = [t for t in all_tags if t not in required]
    need = max(0, total - len(required))
    if need > len(pool):
        need = len(pool)
    extras = random.sample(pool, need)
    return " ".join(required + extras)

class AXContentGenerator(tk.Frame):
    def __init__(self, master):
        super().__init__(master)
        master.title("A环内容生成工具")
        master.geometry("500x300")
        self.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)

        tk.Label(self, text="生成数量：").grid(row=0, column=0, sticky="e")
        self.count_var = tk.IntVar(value=1)
        tk.Spinbox(self, from_=1, to=20, textvariable=self.count_var, width=5).grid(row=0, column=1, sticky="w")

        tk.Label(self, text="输出文件夹：").grid(row=1, column=0, sticky="e")
        self.path_var = tk.StringVar()
        tk.Entry(self, textvariable=self.path_var, width=38).grid(row=1, column=1, columnspan=2, sticky="w")
        tk.Button(self, text="选择...", command=self.choose_folder).grid(row=1, column=3)

        self.start_btn = tk.Button(self, text="开始生成", command=self.start_generation)
        self.start_btn.grid(row=2, column=0, columnspan=4, pady=10)

        self.log = tk.Text(self, height=10)
        self.log.grid(row=3, column=0, columnspan=4, sticky="nsew")
        self.rowconfigure(3, weight=1)
        self.columnconfigure(2, weight=1)

    def choose_folder(self):
        folder = filedialog.askdirectory(title="选择输出文件夹")
        if folder:
            self.path_var.set(folder)

    def start_generation(self):
        count = self.count_var.get()
        out_dir = self.path_var.get().strip()
        if not out_dir:
            messagebox.showwarning("提示", "请先选择输出文件夹")
            return
        self.start_btn.config(state=tk.DISABLED)
        threading.Thread(target=self.generate, args=(count, out_dir), daemon=True).start()

    def generate(self, count, out_dir):
        for i in range(1, count + 1):
            self.append_log(f"● 生成第 {i} 条…")
            try:
                resp = openai.chat.completions.create(
                    model="gpt-4.1",
                    messages=[{"role": "user", "content": PROMPT}],
                    temperature=0.8,
                    max_tokens=600
                )
                text = resp.choices[0].message.content.strip()
                self.append_log(text)

                fields = self.parse_fields(text)
                folder = os.path.join(out_dir, f"A环内容{i}")
                os.makedirs(folder, exist_ok=True)

                cover_doc = Document()
                cover_doc.add_paragraph("封面大标题：")
                cover_doc.add_paragraph(fields.get("封面大标题", ""))
                cover_doc.add_paragraph("封面小标题：")
                cover_doc.add_paragraph(fields.get("封面小标题", ""))
                cover_doc.add_paragraph("封面底部文字：")
                cover_doc.add_paragraph(fields.get("封面底部文字", ""))
                cover_doc.save(os.path.join(folder, "封面描述.docx"))

                content_doc = Document()
                content_doc.add_paragraph("笔记标题：")
                content_doc.add_paragraph(fields.get("笔记标题", ""))
                content_doc.add_paragraph("笔记内容：")
                content_doc.add_paragraph(fields.get("笔记内容", ""))
                content_doc.add_paragraph("")
                tags_line = build_tags(TAGS, required=("#国际特价机票", "#票代"), total=10)
                content_doc.add_paragraph(tags_line)
                content_doc.save(os.path.join(folder, "内容.docx"))

                self.append_log(f"✔ 已保存到 {folder}")
            except Exception as e:
                self.append_log(f"❌ 第 {i} 条生成失败：{e}")

        messagebox.showinfo("完成", "所有内容已生成并保存。")
        self.start_btn.config(state=tk.NORMAL)

    def parse_fields(self, text):
        mapping = {}
        keys = ["封面大标题", "封面小标题", "封面底部文字", "笔记标题", "笔记内容"]
        for idx, key in enumerate(keys):
            pattern = re.escape(key) + r'：\s*'
            match = re.search(pattern, text)
            if not match:
                continue
            start = match.end()
            if idx + 1 < len(keys):
                next_key = keys[idx + 1]
                split_pattern = r'(?=' + re.escape(next_key) + r'：)'
                parts = re.split(split_pattern, text[start:], maxsplit=1)
                value = parts[0].strip()
            else:
                value = text[start:].strip()
            mapping[key] = value
        return mapping

    def append_log(self, msg):
        self.log.insert(tk.END, msg + "\n")
        self.log.see(tk.END)

if __name__ == "__main__":
    root = tk.Tk()
    app = AXContentGenerator(root)
    root.mainloop()
