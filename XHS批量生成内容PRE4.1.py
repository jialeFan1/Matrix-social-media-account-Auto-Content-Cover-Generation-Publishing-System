import os
import re
import json
import math
import time
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import pandas as pd
from openai import OpenAI
from openpyxl import Workbook, load_workbook



# ————— 填入你的 OpenAI API Key —————
API_KEY = "yourkey"
openai = OpenAI(api_key=API_KEY)

# 全局计时器状态
start_time = None
timer_running = False

def update_timer():
    if timer_running:
        elapsed = int(time.time() - start_time)
        h = elapsed // 3600
        m = (elapsed % 3600) // 60
        s = elapsed % 60
        # 更新标签文本
        timer_label.config(text=f"Elapsed: {h:02d}:{m:02d}:{s:02d}")
        # 1秒后再次调用自己
        root.after(1000, update_timer)

selected_files = []
pf_frames = {}
pf_entries = {}
progress_bars = {}

PROMPTS = {
    'A': (
        "你现在是一名专业的小红书运营，参「%s」生成%d条小红书 A 环引流笔记，请结合以下公司/产品详情和测试方向还有矩阵规划的A环引流，要求：\n"
        "1. 标题不超过20字 2. 正文 350-800 字之间都可以（不含标签） 3. 生成 10 个精准标签 4. 封面大标题（10个字以内）/小标题（16字以内）/底部文字（12字以内） 5. 每条内容都要完全从不同的核心出发\n"
        "【A环策略框架】\n"
        "钩子类型：求救提问/痛点提问\n"
        "比如公司是做祛痘产品的，A环的就可以是 示例1：封面大标题：跪求祛痘神器！封面小标题：反复长痘真的好崩溃 封面底部文字： 脸烂了三年 正文标题：还在乱用祛痘产品？脸真的会烂掉！示例2：封面大标题：痘痘闭口退散 封面小标题：求一款不过敏的祛痘产品 封面底部文字： 求敏感肌救星 正文标题： 敏感肌祛痘好物测评❗这款用了直接不红了🔥\n"
        "示例3：封面大标题：痘痘毁了我脸 封面小标题：求推荐靠谱祛痘膏🙏 封面底部文字：  遮瑕都盖不住 正文标题：🧨 闭口+痘痘全灭🔥用了这瓶真的逆天改命！\n"
        "示例4：封面大标题：脸烂到自卑…！封面小标题：到底啥产品能救我？ 封面底部文字：素颜社死中 正文标题：🧨 爆痘女孩救星💥这款产品我愿意回购一辈子！\n"
        "只返回 JSON，不要其他任何文字，格式示例："
        "{\"title\":\"…\",\"content\":\"…\",\"tags\":\"…\",\"cover_main\":\"…\",\"cover_sub\":\"…\",\"cover_footer\":\"…\"}"
    ),
    'B': (
        "你现在是一名专业的小红书运营，参「%s」生成%d条小红书 B 环笔记，请结合以下公司/产品详情和测试方向还有矩阵规划的B环，要求：\n"
        "【B环策略框架】\n"
        "钩子类型：百分百干货\n"
        "目的是植入非常强的干货内容\n"
        "1. 标题不超过20字 2. 正文 350-800 字之间都可以 3. 生成 10 个精准标签 4. 封面大标题（10个字以内）/小标题（16字以内）/底部文字（12字以内） 5. 每条内容都要完全从不同的核心出发\n"
        "只返回 JSON，不要其他任何文字，格式示例："
        "{\"title\":\"…\",\"content\":\"…\",\"tags\":\"…\",\"cover_main\":\"…\",\"cover_sub\":\"…\",\"cover_footer\":\"…\"}"
    ),
    'C': (
        "你现在是一名专业的小红书运营，参「%s」生成%d条小红书 C 环笔记，请结合以下公司/产品详情和测试方向还有矩阵规划的C环，要求：\n"
        "【C环策略框架】\n"
        "钩子类型：痛点提问/群体共鸣/认知颠覆\n"
        "目的是获得非常精准的客户\n"
        "1. 标题不超过20字 2. 正文 350-800 字之间都可以 3. 生成 10 个精准标签 4. 封面大标题（10个字以内）/小标题（16字以内）/底部文字（12字以内） 5. 每条内容都要完全从不同的核心出发\n"
        "只返回 JSON，不要其他任何文字，格式示例："
        "{\"title\":\"…\",\"content\":\"…\",\"tags\":\"…\",\"cover_main\":\"…\",\"cover_sub\":\"…\",\"cover_footer\":\"…\"}"
    )
}

def parse_mapping_excel(path):
    df = pd.read_excel(path)
    for col in ['公司名称','A','B','C']:
        if col not in df.columns:
            raise ValueError(f"窗口创建规缺少列：{col}")
    df['公司名称'] = df['公司名称'].ffill()
    mapping = {}
    for comp in df['公司名称'].unique():
        sub = df[df['公司名称']==comp]
        mapping[comp] = {
            stage: sub[stage].dropna().astype(int).tolist()
            for stage in ['A','B','C']
        }
    return mapping

def generate_notes_stream(company, ring, total_count, location, file_content, log_func, progress):
    calls = math.ceil(total_count / 3)
    produced = 0
    for call_idx in range(calls):
        batch_n = min(3, total_count - produced)
        prompt = PROMPTS[ring] % (company, batch_n)
        log_func(f"  ● [{company}][{ring}] 批 {call_idx+1}/{calls}，生成 {batch_n} 条")
        resp = openai.chat.completions.create(
            model="gpt-4.1", n=1,
            messages=[
                {"role":"system", "content":file_content},
                {"role":"user",   "content":prompt}
            ]
        )
        text = resp.choices[0].message.content
        for js in re.findall(r'\{.*?\}', text, re.DOTALL):
            try:
                data = json.loads(js)
            except:
                continue
            tags = data.get("tags","")
            if isinstance(tags, list):
                tags = " ".join(tags)
            note = {
                "源文件": company,
                "环节": ring,
                "比特窗口序号": "",
                "封面大标题": data.get("cover_main",""),
                "封面小标题": data.get("cover_sub",""),
                "封面底部文字": data.get("cover_footer",""),
                "笔记标题": data.get("title",""),
                "笔记正文": data.get("content",""),
                "笔记标签": tags,
                "作品文件夹": "",
                "添加地点": location,
                "定时时间": "",
                "@用户": "",
                "关联群聊": "",
                "操作状态": "",
                "操作时间": ""
            }
            yield note
            produced += 1
            progress.step(1)

def process_file(path, log_func, progress, mapping):
    base = os.path.basename(path)
    company = base.split("_")[0][1:]
    with open(path, encoding='utf-8') as f:
        lines = [l.rstrip("\n") for l in f]
    file_content = "\n".join(lines)

    e = pf_entries[path]
    try:
        a_total = int(e['a'].get())
        b_total = int(e['b'].get())
        c_total = int(e['c'].get())
    except:
        messagebox.showerror("输入错误", f"{base} 的 A/B/C 数量必须为整数")
        return

    # 先生成一个临时的“原始内容”Excel
    temp_path = os.path.join(os.path.dirname(path), f"__tmp_{company}.xlsx")
    headers = [
        "源文件","环节","比特窗口序号","封面大标题","封面小标题","封面底部文字",
        "笔记标题","笔记正文","笔记标签","作品文件夹","添加地点",
        "定时时间","@用户","关联群聊","操作状态","操作时间"
    ]
    wb0 = Workbook(); ws0 = wb0.active
    ws0.append(headers)

    # 设置进度条最大值
    total = a_total + b_total + c_total
    progress.config(maximum=total)
    progress['value'] = 0

    log_func(f"\n=== {base} 开始生成内容 ===")
    for ring, cnt in [('A', a_total), ('B', b_total), ('C', c_total)]:
        log_func(f"[{company}]{ring} 环 共 {cnt} 条")
        for note in generate_notes_stream(company, ring, cnt, "", file_content, log_func, progress):
            idx = ws0.max_row
            note["作品文件夹"] = f"{company}{idx}"
            ws0.append([note[h] for h in headers])
    wb0.save(temp_path)

    # 再做排版，直接输出最终文件
    formatted = process_content_excel(temp_path, mapping)
    os.remove(temp_path)  # 删除临时文件
    log_func(f"[{company}] ✅ 生成并排版完成：{formatted}")

def process_content_excel(path, mapping):
    base = os.path.splitext(os.path.basename(path))[0]
    comp = base.replace("__tmp_", "")
    if comp not in mapping:
        raise KeyError(f"{comp} 不在窗口创建规划中，可用公司：{list(mapping.keys())}")

    df = pd.read_excel(path)
    win_flat = [(s, w) for s in ['A','B','C'] for w in mapping[comp][s]]
    total_win = len(win_flat)

    subs = {s: df[df['环节']==s].reset_index(drop=True) for s in ['A','B','C']}
    ptr = {s:0 for s in ['A','B','C']}
    blocks = []
    while True:
        any_left = False
        for s, w in win_flat:
            i = ptr[s]
            if i < len(subs[s]):
                row = subs[s].iloc[[i]].copy()
                row['比特窗口序号'] = w
                blocks.append(row)
                ptr[s] += 1
                any_left = True
        if not any_left:
            break

    new_df = pd.concat(blocks, ignore_index=True)
    cols = new_df.columns.tolist()
    cols.remove('比特窗口序号')
    pos = cols.index('环节') + 1
    cols.insert(pos, '比特窗口序号')
    new_df = new_df[cols]

    src_idx = new_df.columns.get_loc('源文件')
    new_df.insert(src_idx, '发布时间', '')
    new_df.insert(src_idx, '发布状态', '')

    out_path = os.path.join(os.path.dirname(path), f"S{comp}发布内容（已排版）.xlsx")
    new_df.to_excel(out_path, index=False)

    wb = load_workbook(out_path)
    ws = wb.active
    hdr = {c.value: c.column for c in ws[1]}
    c_status = hdr['发布状态']
    c_time   = hdr['发布时间']
    cycles   = len(new_df) // total_win

    for i in range(cycles):
        r0 = i*total_win + 2
        r1 = r0 + total_win - 1
        ws.merge_cells(start_row=r0, start_column=c_status,
                       end_row=r1,   end_column=c_status)
        ws.cell(row=r0, column=c_status, value='未发布')
        ws.merge_cells(start_row=r0, start_column=c_time,
                       end_row=r1,   end_column=c_time)
        ws.cell(row=r0, column=c_time,
                value=f"第{i+1}次{'上午' if i%2==0 else '下午'}")

    wb.save(out_path)
    return out_path

def run_processing():
    global start_time, timer_running
    map_path = map_var.get()
    if not map_path:
        messagebox.showwarning('提示', '请选择窗口创建规划 Excel')
        return
    try:
        mapping = parse_mapping_excel(map_path)
    except Exception as e:
        messagebox.showerror('错误', f"解析窗口创建规划失败：{e}")
        return

    # 启动计时
    start_time = time.time()
    timer_running = True
    update_timer()

    select_btn.config(state=tk.DISABLED)
    delete_btn.config(state=tk.DISABLED)
    start_btn.config(state=tk.DISABLED)

    for p in list(selected_files):
        status_label.config(text=f"处理中 {os.path.basename(p)} …")
        root.update()
        process_file(p,
                     log_func=lambda m: log_text.insert(tk.END, m+"\n"),
                     progress=progress_bars[p],
                     mapping=mapping)

    status_label.config(text="全部完成 🎉")
    timer_running = False
    select_btn.config(state=tk.NORMAL)
    delete_btn.config(state=tk.NORMAL)
    start_btn.config(state=tk.NORMAL)

# —— Tkinter 界面 ——
root = tk.Tk()
root.title("TXT→Excel 批量生成&排版工具")
root.geometry("900x600")

# ← 新增：计时器标签
timer_label = tk.Label(root, text="Elapsed: 00:00:00", font=("Arial", 12))
timer_label.pack(pady=5)

map_var = tk.StringVar()
frm_map = tk.Frame(root); frm_map.pack(fill=tk.X, padx=10, pady=5)
tk.Label(frm_map, text="窗口创建规划 Excel：").pack(side=tk.LEFT)
tk.Entry(frm_map, textvariable=map_var, width=60, state='readonly').pack(side=tk.LEFT, padx=5)
tk.Button(frm_map, text="选择", command=lambda: map_var.set(
    filedialog.askopenfilename(title='选择窗口创建规划', filetypes=[('Excel','*.xlsx;*.xls')])
)).pack(side=tk.LEFT)

ctrl = tk.Frame(root); ctrl.pack(pady=5)
select_btn = tk.Button(ctrl, text="选择 TXT 文件", command=lambda: select_file())
select_btn.pack(side=tk.LEFT, padx=5)
delete_btn = tk.Button(ctrl, text="删除选中文件", state=tk.DISABLED,
                       command=lambda: [delete_file(p) for p in list(selected_files)])
delete_btn.pack(side=tk.LEFT, padx=5)
start_btn = tk.Button(ctrl, text="开始生成并排版", state=tk.DISABLED,
                      command=lambda: threading.Thread(target=run_processing, daemon=True).start())
start_btn.pack(side=tk.LEFT, padx=5)

file_frame = tk.Frame(root); file_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=5)
log_text = tk.Text(root, height=10); log_text.pack(fill=tk.BOTH, expand=True, padx=10, pady=5)
status_label = tk.Label(root, text=""); status_label.pack(pady=5)

def select_file():
    paths = filedialog.askopenfilenames(
        title="选择 TXT 文件",
        filetypes=[("Text Files","*.txt")],
        initialdir=os.path.expanduser("~/Desktop")
    )
    for p in paths:
        if p in selected_files:
            messagebox.showwarning("文件重复", f"已选择: {os.path.basename(p)}")
            continue
        name = os.path.splitext(os.path.basename(p))[0]
        if not (name.startswith("S") and name.endswith("_矩阵运营规划")):
            messagebox.showwarning("文件名错误",
                                   "文件名需形如“S公司名称_矩阵运营规划.txt”")
            continue
        selected_files.append(p)
        panel = tk.Frame(file_frame, bd=1, relief=tk.SOLID, padx=5, pady=5)
        panel.pack(fill=tk.X, pady=2)
        pf_frames[p] = panel

        tk.Label(panel, text=os.path.basename(p), width=30, anchor="w") \
            .grid(row=0, column=0, rowspan=2)
        tk.Label(panel, text="A环").grid(row=0, column=1)
        eA = tk.Entry(panel, width=5); eA.grid(row=0, column=2)
        tk.Label(panel, text="B环").grid(row=0, column=3)
        eB = tk.Entry(panel, width=5); eB.grid(row=0, column=4)
        tk.Label(panel, text="C环").grid(row=0, column=5)
        eC = tk.Entry(panel, width=5); eC.grid(row=0, column=6)
        pf_entries[p] = {'a': eA, 'b': eB, 'c': eC}

        bar = ttk.Progressbar(panel, length=200, mode='determinate')
        bar.grid(row=0, column=8, rowspan=2, padx=10)
        progress_bars[p] = bar

    delete_btn.config(state=tk.NORMAL if selected_files else tk.DISABLED)
    start_btn.config(state=tk.NORMAL if selected_files else tk.DISABLED)

def delete_file(path):
    pf_frames[path].destroy()
    selected_files.remove(path)
    del pf_frames[path]
    del pf_entries[path]
    del progress_bars[path]
    delete_btn.config(state=tk.NORMAL if selected_files else tk.DISABLED)
    start_btn.config(state=tk.NORMAL if selected_files else tk.DISABLED)

root.mainloop()

#笔记正文不要tag
# tag用空格分开