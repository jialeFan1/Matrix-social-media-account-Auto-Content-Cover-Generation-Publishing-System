import tkinter as tk
from tkinter import filedialog, messagebox
from PIL import Image, ImageTk

class ForceStretchApp:
    def __init__(self, root):
        self.root = root
        root.title("强制拉伸到 3:4 宽高比")
        root.geometry("680x720")
        self.img = None

        # 按钮区
        btn_frame = tk.Frame(root)
        btn_frame.pack(pady=10)
        tk.Button(btn_frame, text="打开图片", width=15, command=self.open_image).pack(side=tk.LEFT, padx=5)
        tk.Button(btn_frame, text="保存拉伸图", width=15, command=self.save_image).pack(side=tk.LEFT, padx=5)

        # 原图显示
        tk.Label(root, text="原图预览", font=("Arial", 12)).pack(pady=(10,0))
        self.canvas_orig = tk.Label(root)
        self.canvas_orig.pack()

        # 拉伸后显示
        tk.Label(root, text="拉伸后 (3:4)", font=("Arial", 12)).pack(pady=(20,0))
        self.canvas_resized = tk.Label(root)
        self.canvas_resized.pack()

    def open_image(self):
        path = filedialog.askopenfilename(
            filetypes=[("图片文件", "*.png;*.jpg;*.jpeg;*.bmp;*.gif")]
        )
        if not path:
            return
        self.img = Image.open(path)

        # 显示原图缩略
        thumb = self.img.copy()
        thumb.thumbnail((300, 300))
        self.tk_orig = ImageTk.PhotoImage(thumb)
        self.canvas_orig.config(image=self.tk_orig)

        # 强制拉伸：按原宽度计算目标高度，忽略原比例
        w, _ = self.img.size
        new_h = int(w * 9 / 16)
        self.resized = self.img.resize((w, new_h), Image.Resampling.LANCZOS)

        # 显示拉伸后缩略
        thumb2 = self.resized.copy()
        thumb2.thumbnail((300, 300))
        self.tk_res = ImageTk.PhotoImage(thumb2)
        self.canvas_resized.config(image=self.tk_res)

    def save_image(self):
        if not hasattr(self, 'resized'):
            messagebox.showwarning("提示", "请先打开并拉伸图片！")
            return
        save_path = filedialog.asksaveasfilename(
            defaultextension=".jpg",
            filetypes=[("JPEG", "*.jpg"), ("PNG", "*.png"), ("BMP", "*.bmp")]
        )
        if save_path:
            # 保存为你选择的格式，拉伸是强制的
            self.resized.save(save_path)
            messagebox.showinfo("保存成功", f"已保存到：\n{save_path}")

if __name__ == "__main__":
    root = tk.Tk()
    app = ForceStretchApp(root)
    root.mainloop()
