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

# —— PROMPT（除数量外保持不变）——
PROMPT_BASE = """
任务：你是一名专业的小红书新媒体运营，你的业务是国际特价机票，公司叫飞省出行。
你需要随机化或根据输入调整：时间背景、目标人群、叙述角度、文案情绪、emoji使用比例。
生成小红书的封面 标题 文案等，吸引目标用户咨询，但也要测试不同方向的内容吸引力。
你甚至可以介绍我是留学生 13岁来美国游学，旅居世界各地，喜欢出去旅行，这是我自己创办的公司，都行，不需要每次都说，你摇个随机数 3和5就说。
每篇内容类型不要一样 我要测试方向 但要专业，热心，让客户有信任一些 

变量参数（可随时替换测试和参考）

[时间背景]：“返校季”“黄金周”“感恩节出行”等  你自己定 不要说具体月份             
[目标人群]：如“留学生”“探亲访友”“跨国差旅”“自由行游客”等  你自己定
[情绪基调]：如“轻松分享”“理性分析”“亲切关怀”“经验分享”等  你自己定
[亮点组合]：从以下中随机选择多个或你自己定 （不要写出来，你知道就行，因为我在美国这边英文流利，所以能办到很多其他票代办不到的，比如他有个啥事需要实时翻译）
    - 全网比价
    - 全程协同（出行期间所有问题，从大到小，如果你是学生家长，帮你孩子跟老师沟通都可以）
    - 多家航空公司票价对比  
    - 升舱
    - 商务舱3折起  
    - 婴儿摇篮申请  
    - 美国，和其他   英语国家全天候协同帮助，翻译（出海关、租车、酒店、司机沟通）  
    - 低价折扣租车 / 酒店代订（官网价5折起）  
    - 出票正规，信息透明，可直接值机  
    - 机票价格波动监控，帮用户锁低价
    

类型：
① 价格冲击型（核心卖点：低价+数字直击）
目标：第一眼抓住注意力，吸引想省钱的人
适用人群：留学生、探亲、自由行、商务差旅
内容要素：

航线+价格直接放封面（￥1xxxx / 3折起）

强调“比平台低 xx%”或“立省几万”

举近期真实案例，附日期、价格

语言简短直接，情绪偏“冲击+惊喜”

示例：

封面大标题：上海-洛杉矶
封面小标题：商务￥1xxxx 起
笔记标题：返校商务舱机票终于降价啦！

② 服务差异化型（核心卖点：别人没有的全程服务）
目标：体现你不仅卖票，还能全程解决出行问题
适用人群：不会英文的旅客、带娃出行、首次出国、年长客户
内容要素：

强调全程协同、语言支持、落地协助

用“去到回家”“机票只是开始”等情绪化表达

讲真实客户故事（如帮忙过海关、申请婴儿摇篮）

③ 全套省钱型（核心卖点：机票+酒店+租车打包优惠）
目标：吸引需要一站式省钱的客户
适用人群：自由行、探亲访友、长途差旅
内容要素：

三重优惠：机票低价+酒店折扣+租车折扣

用“三重省钱”“机票酒店租车一起省”等关键词

④ 语言无障碍型（核心卖点：出行全程语言协助）
目标：吸引不会英文但想出国的人
适用人群：中老年旅客、探亲、第一次出国
内容要素：

场景化呈现：海关、酒店、租车、司机沟通

用“有我在，不怕听不懂”“你的旅途翻译官”等温暖语句

结合特价机票，降低决策门槛

示例：

封面大标题：国际航班3折起
封面小标题：全程翻译 安心无忧
笔记标题：机票？不，我们送你回家门口

⑤ 高端舒适型（核心卖点：高舱位优惠+舒适体验）
目标：吸引注重舒适度、愿意为体验买单的人
适用人群：商务人士、高净值客户、带娃家庭
内容要素：

商务舱/头等舱 3折起

升舱案例分享

对比经济舱的舒适提升（如躺平睡到目的地）

示例：

封面大标题：国内-洛杉矶
封面小标题：商务舱3折躺飞
笔记标题：这样订省一半

⑥ 真实案例型（核心卖点：用故事打动人）
目标：用客户故事建立信任
适用人群：全人群
内容要素：

用“帮一位客户…”的第一人称叙述

展现你如何解决他们的问题

价格+服务都嵌入故事里

示例：

封面大标题：国际航班3折起
封面小标题：一路护送 从家到家
笔记标题：机票？不，我们送你回家门口

示例：

封面大标题：国际航班3折起
封面小标题：酒店机票租车
笔记标题：不动英文出国？没关系

⑦ 感同身受型（核心卖点：同理心+过来人经验）
目标：用“我懂你”打动客户，让他们觉得你比普通票代更懂需求
适用人群：留学生、家长、第一次出国、长期跨国往返人群
内容要素：

第一人称分享自己的留学/海外生活经历

明确表态“我知道你担心的事”

从旅程细节出发（行李、落地沟通、签证配合、改签等）

把低价+全程协助的优势自然融入故事

情绪基调温暖、真诚，少用硬广词

示例：

封面大标题：国际航班3折起
封面小标题：从出发 到回家
笔记标题：买机票只是开始，我们做到最后
    
    
写作要求

友好、专业、简洁。要让客户产生信任感，差异化拉开

适度使用与[情绪基调]匹配的 emoji

避免敏感词，严格按照以下格式 不要给我返回其他无关说明的内容

封面大标题：
10字以内，直接抓人眼球，和[时间背景]或[亮点组合]相关

封面小标题：
16字以内，补充优势或利益点 

封面底部文字：
12字以内，总结优惠或安心感

笔记标题：
不超过20字，吸引点击，含关键词，[目标人群]或[时间背景]

笔记内容：
笔记内容参考（不是必须参考）：
结合[时间背景]，用[情绪基调]口吻引出需求和亮点  
 按[亮点组合]展开，强调省钱、省时、省心  
轻松引导留言/咨询（如“欢迎交流行程方案✈️”“提早准备，旅程更安心🌏”）
----------------------------------------------------------------------------------------------------------
示例1：
封面大标题：上海-洛杉矶
封面小标题：商务￥1xxxx 起
封面底部文字：全网比价
笔记标题：留学生返校商务舱机票终于降价啦！ 
笔记内容：🎒 留学生&家长的好消息
暑假返校高峰一过，上海-洛杉矶商务舱价格终于从高位回落，现在 ￥1xxxx 起就能躺平飞，比暑期旺季便宜了好几千！

📌 为什么能拿到低价？
因为我们直连多家航司系统，实时对比价格，找到公开平台上看不到的特价舱位，比某程、某猪等平台低 40%+。

📍 近期参考价（实时浮动）：

8.25 上海 ✈ 洛杉矶 商务 ￥1xxxx 起

9 月上旬部分日期 ￥1xxxx-2xxxx 之间

🛠 我们的优势

多家航空公司票价实时比对

IATA 国际航协认证代理，出票正规可查

支持改签、行李加购、升舱等一站式协助

出票后可直接官网值机，安心无忧

💬 想知道你的行程有没有好价？

示例2：
封面大标题：国内-洛杉矶 
封面小标题：商务舱 3折躺飞
封面底部文字：立省几万，不香吗？✈️
笔记标题：8月国内飞洛杉矶，商务舱这样订省一半💼
笔记内容：💼 国内飞洛杉矶商务舱，三折起就能躺平飞
暑假尾声&商务差旅高峰，正价票动辄几万，其实有办法直接砍掉一半以上！

📌 为什么便宜？
因为我们用的是航司内部特价渠道，直连系统出票，比某程、某猪等平台低 50%+，省下的钱够多住几晚五星酒店了。

🛠 我的优势：

IATA 国际航协认证会员

一手代理，一手出票，官网可验票

可对公转账，资质齐全，天眼可查

专注国际特价机票 6 年经验

💬 想查具体日期的特价？

示例3：
封面大标题：商务航班 ￥1xxxx 起
封面小标题：酒店机票租车
封面底部文字：三重省钱
笔记标题：不动英文出国？没关系
笔记内容：🌏 很多人想出国玩、探亲、差旅，但一想到落地后的英语沟通，就有点打退堂鼓：过海关、租车、酒店入住、找司机……全是压力。

飞省出行不仅帮你拿到国际航班3折起的特价，还能一起搞定酒店和租车优惠，最高省到官网价的5折。更重要的是——我们提供全天候英语协助：

出海关不会说？我帮你翻译

租车签合同？我帮你确认细节 搞定全部

酒店入住？我帮你沟通需求

司机接机？我帮你确认时间地点

📌 一站式安排，让你全程专注旅程本身：

航班：全网比价，锁最低价

酒店：低至官网价5折

租车：提前预订更便宜

💬 想去哪、哪天出发，发我就行。剩下的事交给我，你只负责打包行李、开心出发 ✈️

示例4：
封面大标题：国际航班3折起
封面小标题：从出发 到回家
封面底部文字：免费翻译 安心无忧
笔记标题：买机票只是开始，我们做到最后
笔记内容：✈️ 很多人以为，机票代理的工作就是帮你买票。
在飞省出行，我们觉得——出票只是服务的第一步。

我们帮一位第一次带孩子出国的妈妈，从上海飞洛杉矶：

出发前：比价多家航司，锁到商务舱3折票

飞行中：为宝宝申请了婴儿摇篮座，座位靠近洗手间

落地后：遇到海关提问，我们远程英语协助解答

行程中：酒店提前沟通加婴儿床，租车时帮她确认保险条款

📌 这就是飞省出行的差异化：

全程协同：从出发到落地，每一步都有我们

多语言支持：英语国家实时协助，解决沟通障碍

一手渠道：机票、酒店、租车全打包，价格低于主流平台

💬 如果你想要的，不只是便宜的机票，而是安心到达、舒心旅行，那我们正好适合你。

示例5：
封面大标题：国际航班 3 折起
封面小标题：一路护送 从家到家
封面底部文字：全程翻译｜贴心相伴

笔记标题：机票？不，我们送你回家门口
笔记内容：🌏 在飞省出行，我们的服务不是停在你起飞的那一刻，而是送你回到家门口。

前段时间帮一位客户从洛杉矶回国探亲：

出发前：全网比价，锁到直飞3折票

飞行前：帮他升舱、选舒适座位

落地后：安排中文司机接机，直接送到酒店

旅程中：帮忙订酒店、租车，比官网便宜近一半

回程日：提前确认航班、办理值机，回到洛杉矶后安排送回家门口

📌 你买的不只是机票，而是一次从出发到回家的完整安心体验：

航班：全网比价，锁最低价

行程：酒店、租车、接送全搞定

协助：语言翻译、行程变动即时处理

回家：最后一公里也照顾到

💬 如果你想要的不是一张票，而是一场无缝衔接的旅程，告诉我时间和目的地，我们从第一步帮你走到最后一步。
----------------------------------------------------------------------------------------------------------
一定要注意避免敏感词 你知道的！！！！以上所有内容可以参考 但你要有自己的输出，动脑子，像留学生就不要强调全程协助，都留学了，人家也不需要协助
不要说私信或者留言，就抛出但不要说留言或者私信或者评论区。
封面大标题 小标题 底部文字尽量都稍微简短一些
可以都阐述一个东西，但你看情况来
比如：
上海-洛杉矶
1xxxx起
全程商务

或者：
想出国看孩子
不懂英文

封面里的文字要打痛点 直击痛点 或者直击冲击
不要说时间 不要说时间 不要说具体月份时间

翻译这些其他的服务 是从我们这里买了机票才有的 所以你不要只在标题或封面上提翻译等那些 我们不是翻译公司 我们就是做国际航班的

"""

# —— 标签池（末尾一行空格拼接输出）——
TAGS = [
    "#国际机票", "#特价机票", "#廉价机票", "#机票优惠", "#超值出行", "#旅行折扣","#出国旅行",
    "#商务舱折扣", "#机票省钱", "#省钱出行", "#机票促销", "#航班特价", "#机票票代","#出国旅行不懂英文怎么办",
    "#票代", "#国际打折机票", "#国际特价机票", "#国际商务舱", "#商务舱优惠", "#打折商务舱",
    "#超低价机票", "#飞行省钱", "#折扣航线", "#环球旅行", "#机票优惠码", "#航空特惠",
    "#国际长途机票", "#多程联程优惠", "#联程机票优惠", "#旅行省钱技巧", "#度假机票特价",
    "#旅行优惠", "#折扣机票票代", "#专业机票代理", "#打折机票", "#特价旅行套餐",
    "#周末旅行特价", "#旅游省钱攻略", "#全球机票特惠", "#航空里程兑换", "#低价出行"
]

def build_tags(all_tags, required=("#国际特价机票", "#票代"), total=10):
    req = [t for t in required if t in all_tags]
    pool = [t for t in all_tags if t not in req]
    need = max(0, total - len(req))
    need = min(need, len(pool))
    return " ".join(req + random.sample(pool, need))

# —— 将一次返回的多条内容解析成 blocks ——
def parse_blocks(text):
    """
    解析返回中 N 条内容，每条包含：
    封面大标题 / 封面小标题 / 封面底部文字 / 笔记标题 / 笔记内容
    支持多行，支持全角/半角冒号。
    """
    pattern = (
        r"封面大标题[：:]\s*(.*?)\s*"
        r"封面小标题[：:]\s*(.*?)\s*"
        r"封面底部文字[：:]\s*(.*?)\s*"
        r"笔记标题[：:]\s*(.*?)\s*"
        r"笔记内容[：:]\s*(.*?)(?=\n\s*封面大标题[：:]|\Z)"
    )
    blocks = []
    for m in re.finditer(pattern, text, flags=re.S):
        big, small, footer, title, content = m.groups()
        blocks.append({
            "封面大标题": big.strip(),
            "封面小标题": small.strip(),
            "封面底部文字": footer.strip(),
            "笔记标题": title.strip(),
            "笔记内容": content.strip(),
        })
    return blocks

class CXContentGenerator(tk.Frame):
    def __init__(self, master):
        super().__init__(master)
        master.title("C环内容生成工具（批量）")
        master.geometry("560x360")
        self.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)

        # 批次数（调用次数）
        tk.Label(self, text="批次数：").grid(row=0, column=0, sticky="e")
        self.batch_count_var = tk.IntVar(value=1)
        tk.Spinbox(self, from_=1, to=50, textvariable=self.batch_count_var, width=6).grid(row=0, column=1, sticky="w")

        # 每批条数（一次性返回多少条）
        tk.Label(self, text="每批条数：").grid(row=0, column=2, sticky="e")
        self.items_per_batch_var = tk.IntVar(value=5)
        tk.Spinbox(self, from_=1, to=20, textvariable=self.items_per_batch_var, width=6).grid(row=0, column=3, sticky="w")

        # 输出路径
        tk.Label(self, text="输出文件夹：").grid(row=1, column=0, sticky="e")
        self.path_var = tk.StringVar()
        tk.Entry(self, textvariable=self.path_var, width=38).grid(row=1, column=1, columnspan=3, sticky="w")
        tk.Button(self, text="选择...", command=self.choose_folder).grid(row=1, column=4)

        # 开始按钮
        self.start_btn = tk.Button(self, text="开始生成", command=self.start_generation)
        self.start_btn.grid(row=2, column=0, columnspan=5, pady=10)

        # 进度与日志
        self.progress = ttk.Progressbar(self, length=520, mode='determinate')
        self.progress.grid(row=3, column=0, columnspan=5, pady=6)
        self.log = tk.Text(self, height=10)
        self.log.grid(row=4, column=0, columnspan=5, sticky="nsew")

        self.rowconfigure(4, weight=1)
        self.columnconfigure(3, weight=1)

    def choose_folder(self):
        folder = filedialog.askdirectory(title="选择输出文件夹")
        if folder:
            self.path_var.set(folder)

    def start_generation(self):
        batches = self.batch_count_var.get()
        n_per = self.items_per_batch_var.get()
        out_dir = self.path_var.get().strip()
        if not out_dir:
            messagebox.showwarning("提示", "请先选择输出文件夹")
            return
        self.start_btn.config(state=tk.DISABLED)
        # 预估总数用于进度条
        self.progress['maximum'] = batches * n_per
        threading.Thread(target=self.generate, args=(batches, n_per, out_dir), daemon=True).start()

    def generate(self, batches, n_per, out_dir):
        idx_global = 0
        try:
            for b in range(1, batches + 1):
                self.append_log(f"● 第 {b}/{batches} 批：请求 {n_per} 条…")

                # 拼接最终 PROMPT（仅改“数量”这一行）
                prompt = PROMPT_BASE + f"\n一次性给我{n_per}条不同的！"

                resp = openai.chat.completions.create(
                    model="gpt-4.1-2025-04-14",
                    messages=[{"role": "user", "content": prompt}],
                    temperature=0.9,
                    max_tokens=2000
                )
                text = resp.choices[0].message.content.strip()
                blocks = parse_blocks(text)

                if not blocks:
                    self.append_log("（未解析到任何条目，可能模型未按格式返回）")
                    continue

                for block in blocks:
                    idx_global += 1
                    folder = os.path.join(out_dir, f"C环内容{idx_global}")
                    os.makedirs(folder, exist_ok=True)

                    # 封面描述
                    cover_doc = Document()
                    cover_doc.add_paragraph("封面大标题：")
                    cover_doc.add_paragraph(block.get("封面大标题", ""))
                    cover_doc.add_paragraph("封面小标题：")
                    cover_doc.add_paragraph(block.get("封面小标题", ""))
                    cover_doc.add_paragraph("封面底部文字：")
                    cover_doc.add_paragraph(block.get("封面底部文字", ""))
                    cover_doc.save(os.path.join(folder, "封面描述.docx"))

                    # 内容
                    content_doc = Document()
                    content_doc.add_paragraph("笔记标题：")
                    content_doc.add_paragraph(block.get("笔记标题", ""))
                    content_doc.add_paragraph("笔记内容：")
                    content_doc.add_paragraph(block.get("笔记内容", ""))
                    content_doc.add_paragraph("")  # 空一行
                    tags_line = build_tags(TAGS, required=("#国际特价机票", "#票代"), total=10)
                    content_doc.add_paragraph(tags_line)
                    content_doc.save(os.path.join(folder, "内容.docx"))

                    self.append_log(f"  ✔ 已保存到 {folder}")
                    self.progress['value'] = idx_global

            messagebox.showinfo("完成", f"已生成 {idx_global} 条内容。")
        except Exception as e:
            messagebox.showerror("错误", str(e))
        finally:
            self.start_btn.config(state=tk.NORMAL)

    def append_log(self, msg):
        self.log.insert(tk.END, msg + "\n")
        self.log.see(tk.END)

if __name__ == "__main__":
    root = tk.Tk()
    app = CXContentGenerator(root)
    root.mainloop()
