import os
import re
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import time
from docx import Document
import openai

# 填入你的 OpenAI API Key
openai.api_key = "yourkey"

# 全局变量
selected_files = []
selected_basenames = set()
progress_bars = {}
pf_frames = {}

def select_files():
    global selected_files
    paths = filedialog.askopenfilenames(
        title='选择TXT文件（可多选）',
        filetypes=[('Text Files','*.txt')],
        initialdir=os.path.expanduser('~/Desktop')
    )
    if not paths:
        return
    added = False
    for p in paths:
        base = os.path.basename(p)
        name = os.path.splitext(base)[0]
        # 检查文件名格式：必须以“S”开头且包含“矩阵运营规划”
        if not (name.startswith('S') and '矩阵运营规划' in name):
            messagebox.showwarning(
                "文件名错误",
                '必须上传“矩阵运营规划”文件，这里你上传错误了，\n想想自己有没有仔细阅读“业务培训手册”并重新阅读。'
            )
            continue
        if p not in selected_files:
            selected_files.append(p)
            selected_basenames.add(base)
            file_listbox.insert(tk.END, base)
            # 为该文件创建进度条
            frame = tk.Frame(file_frame, bg='#2e2e2e')
            frame.pack(fill=tk.X, pady=2)
            bar = ttk.Progressbar(
                frame, style="blue.Horizontal.TProgressbar",
                orient='horizontal', length=300, mode='determinate'
            )
            bar.pack(side=tk.RIGHT, padx=10)
            progress_bars[p] = bar
            pf_frames[p] = frame
            added = True
    if not added:
        log_text.insert(tk.END, '等待运行\n')
    # 只有当至少有一个有效文件时，才启用“开始生成”按钮
    start_btn.config(state=tk.NORMAL if selected_files else tk.DISABLED)
    delete_btn.config(state=tk.NORMAL if selected_files else tk.DISABLED)

def delete_selected_file():
    sel = file_listbox.curselection()
    if not sel:
        return
    idx = sel[0]
    base = file_listbox.get(idx)
    for p in selected_files:
        if os.path.basename(p) == base:
            selected_files.remove(p)
            selected_basenames.remove(base)
            # 销毁对应的进度条 UI
            progress_bars[p].destroy()
            del progress_bars[p]
            pf_frames[p].destroy()
            del pf_frames[p]
            break
    file_listbox.delete(idx)
    if not selected_files:
        start_btn.config(state=tk.DISABLED)
        delete_btn.config(state=tk.DISABLED)

def run_generation():
    """在后台线程中执行的批量生成逻辑"""
    root.after(0, lambda: select_btn.config(state=tk.DISABLED))
    root.after(0, lambda: delete_btn.config(state=tk.DISABLED))
    root.after(0, lambda: start_btn.config(state=tk.DISABLED))
    root.after(0, lambda: log_text.insert(tk.END, '\n=== 开始批量生成Word文档 ===\n'))

    start_times = {}
    overall_start = time.time()

    for p in selected_files:
        name = os.path.basename(p)
        root.after(0, lambda n=name: status_label.config(text=f"处理中：{n}"))
        start_times[p] = time.time()

        generate_profiles_word(
            p,
            lambda msg: root.after(0, lambda m=msg: log_text.insert(tk.END, m+'\n')),
            progress_bars[p]
        )

        elapsed = time.time() - start_times[p]
        root.after(0, lambda e=elapsed, n=name: status_label.config(
            text=f"{n} 处理完成，耗时 {e:.2f} 秒"
        ))

    total_elapsed = time.time() - overall_start
    root.after(0, lambda: status_label.config(
        text=f"全部完成 🎉  耗时：{total_elapsed:.2f} 秒"
    ))
    root.after(0, lambda: select_btn.config(state=tk.NORMAL))
    root.after(0, lambda: delete_btn.config(state=tk.NORMAL))
    root.after(0, lambda: start_btn.config(state=tk.DISABLED))

def start_generation():
    if not selected_files:
        return
    threading.Thread(target=run_generation, daemon=True).start()

def generate_profiles_word(txt_path, log_func, progress):
    with open(txt_path, 'r', encoding='utf-8') as f:
        lines = f.readlines()

    # 解析账号数量
    account_count = None
    for i, line in enumerate(lines):
        if line.strip().startswith('账号数量'):
            parts = line.replace('：', ':').split(':', 1)
            if len(parts) > 1 and parts[1].strip().isdigit():
                account_count = int(parts[1].strip())
            elif i + 1 < len(lines) and lines[i + 1].strip().isdigit():
                account_count = int(lines[i + 1].strip())
            break
    if account_count is None:
        root.after(0, lambda: messagebox.showerror(
            '错误', f'{os.path.basename(txt_path)}：未找到有效的“账号数量”。'
        ))
        return

    log_func(f"检测到账号数量：{account_count}")

    # 内容上下文（去掉“账号数量”行）
    content = ''.join(
        line for idx, line in enumerate(lines)
        if not line.strip().startswith('账号数量') and not
        (idx > 0 and lines[idx - 1].strip().startswith('账号数量') and line.strip().isdigit())
    )

    progress['maximum'] = account_count
    progress['value'] = 0

    # 提取 company_name：去掉前缀 'S'，只保留 '_' 前的公司名
    filename = os.path.splitext(os.path.basename(txt_path))[0]
    company = filename.split('_')[0][1:]  # 去掉首字符 'S'

    doc = Document()
    doc.add_heading(company + ' - 小红书昵称&简介列表', level=1)

    for idx in range(1, account_count + 1):
        prompt = f"""
你现在是一名小红书新媒体运营，再给以下公司做运营，根据以下文件内容，和账号规划，生成小红书账号{idx}的昵称和主页简介：
{content}
注意区分A环B环C环账号类型的区别

只返回“昵称：” 和 “主页简介：” 主页简介要4行，可以带合适的emoji，不要多余说明，切记不要带小红书敏感词汇。
小红书昵称：
个性鲜明+关键词定位
比如是做祛痘产品的
那么你的A环账号的昵称就是：闭口烂脸女孩自救日记📒 
痘痘肌亲测避雷姐
等
B环账号的昵称就是 公司名称稍作修改一下
C环账号的昵称就是要有精准关键词
昵称不得超过12个字

小红书简介设置讲究
三秒打动人+明确人设
简介=快速让人知道你是谁+能提供什么价值。

回复的顺序需要按照ABC环的账号数量顺序来，格式必须严格按照：
账号：
{idx}
昵称：
小红书昵称
简介：
小红书简介
小红书简介
小红书简介
小红书简介
"""
        resp = openai.chat.completions.create(
            model='gpt-4.1',
            messages=[{'role':'user','content':prompt}]
        )

        # 解析 API 返回内容
        lines_out = resp.choices[0].message.content.strip().splitlines()
        nickname = ''
        intro_lines = []
        mode = False
        awaiting_nickname = False

        for line in lines_out:
            line_str = line.strip()
            if awaiting_nickname and line_str:
                nickname = line_str
                awaiting_nickname = False
                continue
            if re.match(r'^昵称[：:]', line_str):
                parts = re.split(r'[：:]', line_str, 1)
                if len(parts) > 1 and parts[1].strip():
                    nickname = parts[1].strip()
                else:
                    awaiting_nickname = True
                continue
            if re.match(r'^(?:主页简介|简介)[：:]', line_str):
                parts = re.split(r'[：:]', line_str, 1)
                if len(parts) > 1 and parts[1].strip():
                    intro_lines.append(parts[1].strip())
                mode = True
                continue
            if mode and len(intro_lines) < 4 and line_str:
                intro_lines.append(line_str)

        intro_lines = intro_lines[:4]

        # 写入 Word
        doc.add_paragraph(f"账号：{company}{idx}")
        doc.add_paragraph(f"昵称：{nickname}")
        doc.add_paragraph("简介：")
        for intro in intro_lines:
            doc.add_paragraph(intro)
        doc.add_page_break()

        log_func(f"账号{idx} 已写入Word。")
        progress['value'] += 1
        root.update()

    out_file = f"{company}_昵称&简介.docx"
    out_path = os.path.join(os.path.dirname(txt_path), out_file)
    doc.save(out_path)

# ====== UI 界面 ======
root = tk.Tk()
root.title('小红书昵称与简介生成器')
root.configure(bg='#1e1e1e')
root.geometry('650x750')
root.resizable(True, True)

style = ttk.Style()
style.theme_use('default')
style.configure("blue.Horizontal.TProgressbar",
                troughcolor='#444444', background='#4c9aff', thickness=8)

title_label = tk.Label(root,
                       text='小红书昵称与简介生成器',
                       bg='#1e1e1e', fg='#ffffff',
                       font=('Arial', 22, 'bold'))
title_label.pack(pady=(20, 10))

tip_label = tk.Label(root,
                     text='可多选TXT文件，重复选择不会覆盖，生成时依次处理所有文件。',
                     bg='#1e1e1e', fg='#bbbbbb',
                     font=('Arial', 10))
tip_label.pack(pady=(0, 20))

file_frame = tk.Frame(root, bg='#2e2e2e')
file_frame.pack(fill=tk.X, padx=20)
file_listbox = tk.Listbox(file_frame, bg='#333333', fg='#eeeeee',
                          height=6, font=('Consolas', 11))
file_listbox.pack(side=tk.LEFT, fill=tk.X, expand=True)

ctrl_frame = tk.Frame(root, bg='#1e1e1e')
ctrl_frame.pack(pady=15)
select_btn = tk.Button(ctrl_frame, text='选择TXT文件',
                       font=('Arial',12), bg='#4c9aff', fg='white', bd=0,
                       padx=20, pady=8, command=select_files)
select_btn.pack(side=tk.LEFT, padx=5)
delete_btn = tk.Button(ctrl_frame, text='删除选中文件',
                       font=('Arial',12), bg='#dc3545', fg='white', bd=0,
                       padx=20, pady=8, state=tk.DISABLED,
                       command=delete_selected_file)
delete_btn.pack(side=tk.LEFT, padx=5)
start_btn = tk.Button(ctrl_frame, text='开始生成',
                      font=('Arial',12), bg='#28a745', fg='white', bd=0,
                      padx=20, pady=8, state=tk.DISABLED,
                      command=start_generation)
start_btn.pack(side=tk.LEFT, padx=5)

log_text = tk.Text(root, height=10, bg='#2a2a2a', fg='#dcdcdc',
                   font=('Consolas',10), bd=0)
log_text.pack(fill=tk.BOTH, expand=True, padx=20, pady=10)

status_label = tk.Label(root, text='', bg='#1e1e1e', fg='white',
                        font=('Arial', 14))
status_label.pack(pady=(0,10))

footer = tk.Label(root, text='© 烁欣科技',
                  bg='#1e1e1e', fg='#555555', font=('Arial',9))
footer.pack(side=tk.BOTTOM, pady=5)

root.mainloop()
