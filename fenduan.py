import tkinter as tk
from tkinter import filedialog, messagebox
from docx import Document
import threading
import os

def process_text(text):
    result = ""
    last_punc_index = -1
    i = 0
    while i < len(text):
        char = text[i]
        result += char

        if char in ['。', '.', '？', '?']:
            # 条件 1：后面必须是空格
            if i + 1 >= len(text) or text[i + 1] != ' ':
                i += 1
                continue

            # 条件 2：与上一个句号/问号之间的内容长度 >= 15（剔除空格）
            sentence_fragment = text[last_punc_index + 1:i]
            if len(sentence_fragment.strip()) < 60:
                i += 1
                continue

            # 满足条件，换行
            result += '\n'
            last_punc_index = i

        i += 1
    return result

def process_docx(file_path):
    doc = Document(file_path)
    new_doc = Document()

    for para in doc.paragraphs:
        processed = process_text(para.text)
        for line in processed.strip().split('\n'):
            new_doc.add_paragraph(line.strip())

    # 保存为新文件
    base, ext = os.path.splitext(file_path)
    new_path = base + "_processed" + ext
    new_doc.save(new_path)
    return new_path

def run_processing():
    file_path = filedialog.askopenfilename(filetypes=[("Word Files", "*.docx")])
    if not file_path:
        return
    status_label.config(text="处理中...")
    threading.Thread(target=process_and_notify, args=(file_path,), daemon=True).start()

def process_and_notify(file_path):
    try:
        output_path = process_docx(file_path)
        status_label.config(text="处理完成！")
        messagebox.showinfo("成功", f"处理完成，文件保存为：\n{output_path}")
    except Exception as e:
        status_label.config(text="处理失败")
        messagebox.showerror("错误", f"出错：{e}")

# 创建 UI 窗口
root = tk.Tk()
root.title("智能换行工具")
root.geometry("400x150")

frame = tk.Frame(root)
frame.pack(pady=20)

btn = tk.Button(frame, text="选择 Word 文件", command=run_processing)
btn.pack()
 
status_label = tk.Label(root, text="")
status_label.pack(pady=10)

root.mainloop()