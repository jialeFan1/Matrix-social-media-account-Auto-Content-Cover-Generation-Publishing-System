import os
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import time
import threading
import openai

# 填入你的 OpenAI API Key
API_KEY = "yourkey"
openai.api_key = API_KEY

# 存储选中的文件路径及其对应的进度条和UI组件
selected_files = []
selected_basenames = set()
progress_bars = {}
pf_frames = {}

def process_file(path: str, log_func, progress):
    try:
        progress['value'] = 0
        progress.update()

        base_name = os.path.basename(path)
        name_part = os.path.splitext(base_name)[0]
        company = (
            name_part[1:name_part.index("_详情")]
            if name_part.startswith("S") and "_详情" in name_part
            else name_part
        )

        with open(path, "r", encoding="utf-8") as f:
            lines = f.readlines()
        account_count = int(lines[0].strip())
        location = lines[1].strip()
        tracks = lines[2].strip()
        client_pref = ""
        if lines[-1].startswith("客户倾向的引流方向"):
            client_pref = lines[-1].split("：",1)[1].strip()
            desc_lines = lines[3:-1]
        else:
            desc_lines = lines[3:]
        desc = "".join(desc_lines).strip()

        messages = []

        # 1. 公司/产品详情
        log_func(f"[{base_name}] 1. 生成公司/产品信息详情...")
        p1 = (
            "作为专业商业文案助手，请基于以下文本素材撰写完整且精确的公司/产品介绍。要求如下：\n\n"
            "1. **叙述视角**：采用第一人称企业主体（我们/本公司）\n"
            "2. **内容规范**：\n"
            "   - 必须包含：完整项目名称、核心技术特征、差异化优势、典型应用场景\n"
            "   - 严格保持原始信息完整性，不得遗漏或删减任何现有细节\n"
            "   - 绝对禁止添加未提及的数据、功能或虚构内容\n"
            "3. **结构要求**：\n"
            "   - 单一段落形式，保持专业连贯的叙述流\n"
            "   - 通过语义衔接词实现内容自然过渡\n"
            "   - 关键要素采用'【】'符号进行强调\n"
            "4. **语言风格**：\n"
            "   - 专业性与可读性平衡的商业文体\n"
            "   - 精准的技术术语与易懂的说明结合\n"
            "   - 避免营销性夸张表述，保持客观务实\n\n"
            "请按以下结构组织内容：\n"
            "项目定义 -> 核心技术解析 -> 竞争优势阐述 -> 应用场景说明\n\n"
            f"待处理文本：\n{desc}\n\n"
            "输出要求：直接返回优化文本，不使用任何标记格式"
        )
        messages.append({"role": "user", "content": p1})
        resp1 = openai.chat.completions.create(
            model="gpt-4.1",
            messages=messages
        )
        detail = resp1.choices[0].message.content
        log_func(f"[{base_name}] 完成公司详情")
        progress['value'] = 1; progress.update()

        # 2. 赛道概括
        log_func(f"[{base_name}] 2. 获取赛道概括...")
        p2 = f"请用一句话概括该行业在小红书中的大赛道，并简洁描述其核心领域：\n{tracks}"
        messages.extend([
            {"role": "assistant", "content": detail},
            {"role": "user", "content": p2}
        ])
        resp2 = openai.chat.completions.create(
            model="gpt-4.1",
            messages=messages
        )
        track_resp = resp2.choices[0].message.content
        log_func(f"[{base_name}] 完成赛道概括")
        progress['value'] = 2; progress.update()

        # 3. 目标人群画像
        log_func(f"[{base_name}] 3. 描述目标人群画像...")
        p3 = (
            f"基于以下信息详情：{detail}\n赛道：{track_resp}，请用一句话精准描述私域引流的目标人群画像，人群：比如老人，家长，应届生，性别，年龄分布，可以是多个人群也可以是比较精准的人群，突出关键特征和痛点，不要多余的信息。"
        )
        messages.extend([
            {"role": "assistant", "content": track_resp},
            {"role": "user", "content": p3}
        ])
        resp3 = openai.chat.completions.create(
            model="gpt-4.1",
            messages=messages
        )
        audience = resp3.choices[0].message.content
        log_func(f"[{base_name}] 完成人群画像")
        progress['value'] = 3; progress.update()

        # 4. 引流测试方向
        log_func(f"[{base_name}] 4. 提出测试方向...")
        p4 = (
            "作为资深小红书私域增长顾问，请基于以下企业信息并参考客户引流方向，给出可落地的引流方向方案：\n\n"
            "【数据输入】\n"
            f"企业档案：{detail}\n"
            f"垂直赛道：{track_resp}\n"
            f"核心客群画像：{audience}\n"
            f"引流偏好：{client_pref}\n\n"
            "【策略要求】\n"
            "1. 方向生成原则：\n"
            "   √ 必须从\"用户路径-内容价值-交互设计\"三维度推导\n"
            "   参考客户引流方向\n"
            "   √ 每个方向需体现平台特性（种草/合集/话题等）\n"
            "   √ 深度绑定企业提供的核心优势\n"
            "2. 内容禁令：\n"
            "   × 不得出现\"视频\"及任何形式暗示\n"
            "   × 不得涉及未验证的运营手段\n"
            "   × 禁用营销黑话/平台违禁词\n"
            "3. 创新约束：\n"
            "   ! 需融合引流偏好×核心客群需求交叉点\n"
            "   ! 突出赛道差异化特质\n\n"
            "【输出规范】\n"
            "▶ 5-10个战略级方向（非执行层创意）\n"
            "▶ 严格遵循格式：\n"
            "方向名称（不超过12字）\n"
            "└ 价值定位说明（28字内，含痛点+解决方案关键词）\n"
            "▶ 禁止：编号/符号/换行符等非文字内容"
        )
        messages.extend([
            {"role": "assistant", "content": audience},
            {"role": "user", "content": p4}
        ])
        resp4 = openai.chat.completions.create(
            model="gpt-4.1",
            messages=messages
        )
        test_dirs = resp4.choices[0].message.content
        log_func(f"[{base_name}] 完成测试方向")
        progress['value'] = 4; progress.update()

        # 5. 分配账号与方向
        log_func(f"[{base_name}] 5. 分配账号与方向...")
        a_count = max(1, round(account_count * 0.4))
        b_count = max(1, round(account_count * 0.1))
        c_count = account_count - a_count - b_count
        p5 = (
            "在小红书，封面大标题（10个字以内）/小标题（16字以内）/底部文字（12字以内）/正文标题（20字以内）这些就像“钩子”，第一步必须牢牢抓住用户的眼球。一个好的宣传，核心在于唤起情绪+制造好奇心+激发行动欲望。你需要在短短20字以内，激起用户想点击的冲动，让标题既清晰又有情绪张力。记住，标题不是告诉答案，而是引发强烈的好奇和情绪反应，让人忍不住点进去。最终目的是，让用户觉得不点开就亏了！作为专业级小红书私域增长架构师，请根据文档信息生成ABC三环的：“封面大标题，封面小标题，封面底部文字，正文标题”。每环10组：\n"
            "“封面大标题，封面小标题，封面底部文字，正文标题”为一组 \n"
            f"◆ A环引流(40%账号：账号1-{a_count})：\n"
            "【A环策略框架】\n"
            "钩子类型：求救提问/痛点提问\n"
            "比如公司是做祛痘产品的，A环的就可以是 示例1：封面大标题：跪求祛痘神器！封面小标题：反复长痘真的好崩溃 封面底部文字： 脸烂了三年 正文标题：还在乱用祛痘产品？脸真的会烂掉！示例2：封面大标题：痘痘闭口退散 封面小标题：求一款不过敏的祛痘产品 封面底部文字： 求敏感肌救星 正文标题： 敏感肌祛痘好物测评❗这款用了直接不红了🔥\n"
            "示例3：封面大标题：痘痘毁了我脸 封面小标题：求推荐靠谱祛痘膏🙏 封面底部文字：  遮瑕都盖不住 正文标题：🧨 闭口+痘痘全灭🔥用了这瓶真的逆天改命！\n"
            "示例4：封面大标题：脸烂到自卑…！封面小标题：到底啥产品能救我？ 封面底部文字：素颜社死中 正文标题：🧨 爆痘女孩救星💥这款产品我愿意回购一辈子！\n"
            
            f"◆ B环截流(10%账号 账号{a_count+1}-{a_count+b_count})：\n"
            "【B环策略框架】\n"
            "钩子类型：100%干货\n"
            "目的是植入非常强的干货内容\n"
            
            f"◆ C环转化(50%账号：账号{a_count+b_count+1}-{account_count})：\n"
            "【C环策略框架】\n"
            "钩子类型：痛点提问/群体共鸣/认知颠覆\n"
            "目的是获得非常精准的客户\n"
            "回复格式必须包含每环的帐号范围"
        )
        messages.extend([
            {"role": "assistant", "content": test_dirs},
            {"role": "user", "content": p5}
        ])
        resp5 = openai.chat.completions.create(
            model="gpt-4.1",
            messages=messages
        )
        allocations = resp5.choices[0].message.content
        log_func(f"[{base_name}] 完成账号规划")
        progress['value'] = 5; progress.update()

        # 写入纯文本输出文件
        out_name = f"S{company}_矩阵运营规划.txt"
        out_path = os.path.join(os.path.dirname(path), out_name)
        with open(out_path, "w", encoding="utf-8") as f:
            f.write("账号数量：\n")
            f.write(f"{account_count}\n")
            f.write("地点：\n")
            f.write(f"{location}\n")
            f.write("公司/产品详情：\n")
            f.write(detail + "\n")
            f.write("赛道：\n")
            f.write(track_resp + "\n")
            f.write("目标人群画像：\n")
            f.write(audience + "\n")
            f.write("测试方向：\n")
            for line in test_dirs.split("\n"):
                f.write(line + "\n")
            f.write("\n矩阵规划：\n")
            for line in allocations.split("\n"):
                f.write(line + "\n")

        log_func(f"[{base_name}] 已保存: {out_path}")

    except Exception as e:
        messagebox.showerror("处理错误", str(e))

# === GUI 初始化 ===
root = tk.Tk()
root.title("烁欣科技 - 运营规划生成器")
root.configure(bg='#1e1e1e')
root.geometry("650x750")

style = ttk.Style()
style.theme_use('default')
style.configure("blue.Horizontal.TProgressbar",
                troughcolor='#444444', background='#4c9aff', thickness=8)

title_label = tk.Label(root, text="烁欣科技 运营规划工具", bg='#1e1e1e', fg='#ffffff', font=("Arial", 22, "bold"))
title_label.pack(pady=(20, 10))
tip_label = tk.Label(root, text="请选择TXT文件，重复文件将被提示并跳过。", bg='#1e1e1e', fg='#bbbbbb', font=("Arial", 10))
tip_label.pack(pady=(0, 20))

file_frame = tk.Frame(root, bg='#2e2e2e')
file_frame.pack(fill=tk.X, padx=20)
file_listbox = tk.Listbox(file_frame, bg='#333333', fg='#eeeeee', height=6, font=("Consolas", 11))
file_listbox.pack(side=tk.LEFT, fill=tk.X, expand=True)

ctrl_frame = tk.Frame(root, bg='#1e1e1e')
ctrl_frame.pack(pady=15)
select_btn = tk.Button(ctrl_frame, text="选择TXT文件", command=lambda: select_file(), font=("Arial",12), bg='#4c9aff', fg='white', bd=0, padx=20, pady=8)
select_btn.pack(side=tk.LEFT, padx=5)
delete_btn = tk.Button(ctrl_frame, text="删除选中文件", state=tk.DISABLED, command=lambda: delete_selected_file(), font=("Arial",12), bg='#dc3545', fg='white', bd=0, padx=20, pady=8)
delete_btn.pack(side=tk.LEFT, padx=5)
process_btn = tk.Button(ctrl_frame, text="开始处理", state=tk.DISABLED, command=lambda: start_processing(), font=("Arial",12), bg='#28a745', fg='white', bd=0, padx=20, pady=8)
process_btn.pack(side=tk.LEFT, padx=5)

log_text = tk.Text(root, height=18, bg='#2a2a2a', fg='#dcdcdc', font=("Consolas",10), bd=0)
log_text.pack(fill=tk.BOTH, expand=True, padx=20, pady=10)

status_label = tk.Label(root, text="", bg='#1e1e1e', fg='#ffffff', font=("Arial",14))
status_label.pack(pady=(0,10))
footer = tk.Label(root, text="© 烁欣科技", bg='#1e1e1e', fg='#555555', font=("Arial", 9))
footer.pack(side=tk.BOTTOM, pady=5)

def select_file():
    global selected_files, selected_basenames
    paths = filedialog.askopenfilenames(title="选择输入TXT文件", filetypes=[("Text Files","*.txt")], initialdir=os.path.expanduser("~/Desktop"))
    for path in paths:
        base = os.path.basename(path)
        if base in selected_basenames:
            messagebox.showwarning("文件重复", f"文件名已存在: {base}")
            continue
        selected_basenames.add(base)
        selected_files.append(path)
        file_listbox.insert(tk.END, base)
        pf_frame = tk.Frame(file_frame, bg='#2e2e2e')
        pf_frame.pack(fill=tk.X, pady=2)
        pf_bar = ttk.Progressbar(pf_frame, style="blue.Horizontal.TProgressbar", orient='horizontal', length=300, mode='determinate', maximum=5)
        pf_bar.pack(side=tk.RIGHT, padx=10)
        progress_bars[path] = pf_bar
        pf_frames[path] = pf_frame
    if selected_files:
        process_btn.config(state=tk.NORMAL)
        delete_btn.config(state=tk.NORMAL)

def delete_selected_file():
    sel = file_listbox.curselection()
    if not sel:
        return
    idx = sel[0]
    base = file_listbox.get(idx)
    for path in selected_files:
        if os.path.basename(path) == base:
            selected_files.remove(path)
            selected_basenames.remove(base)
            progress_bars[path].destroy()
            del progress_bars[path]
            pf_frames[path].destroy()
            del pf_frames[path]
            break
    file_listbox.delete(idx)
    if not selected_files:
        process_btn.config(state=tk.DISABLED)
        delete_btn.config(state=tk.DISABLED)

def run_all():
    total_start = time.time()
    for path in list(selected_files):
        basename = os.path.basename(path)
        root.after(0, lambda b=basename: status_label.config(text=f"处理中（请勿关闭窗口）：{b}"))
        start_time = time.time()
        process_file(
            path,
            lambda msg: root.after(0, lambda m=msg: log_text.insert(tk.END, m+"\n")),
            progress_bars[path]
        )
        elapsed = time.time() - start_time
        root.after(0, lambda e=elapsed, b=basename: status_label.config(
            text=f"{b} 处理完成，耗时 {e:.2f} 秒"
        ))
    total_elapsed = time.time() - total_start
    root.after(0, lambda: status_label.config(
        text=f"全部完成 🎉  耗时：{total_elapsed:.2f} 秒"
    ))
    root.after(0, lambda: select_btn.config(state=tk.NORMAL))
    root.after(0, lambda: delete_btn.config(state=tk.NORMAL))
    root.after(0, lambda: process_btn.config(state=tk.NORMAL))

def start_processing():
    select_btn.config(state=tk.DISABLED)
    delete_btn.config(state=tk.DISABLED)
    process_btn.config(state=tk.DISABLED)
    tip_label.config(text="")
    threading.Thread(target=run_all, daemon=True).start()

root.mainloop()
