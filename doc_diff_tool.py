import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext
import docx
import difflib
import os

class DocDiffApp:
    def __init__(self, root):
        self.root = root
        self.root.title("文书内容比对助手 (DocDiff)")
        self.root.geometry("1000x700")

        # 存储文件路径
        self.file_path_a = ""
        self.file_path_b = ""

        # --- 顶部控制区 ---
        control_frame = tk.Frame(root, padx=10, pady=10)
        control_frame.pack(fill=tk.X)

        # 文件 A 选择
        self.btn_a = tk.Button(control_frame, text="选择旧版本/文书 A", command=self.load_file_a)
        self.btn_a.grid(row=0, column=0, padx=5, pady=5)
        self.label_a = tk.Label(control_frame, text="未选择文件", fg="gray")
        self.label_a.grid(row=0, column=1, sticky="w", padx=5)

        # 文件 B 选择
        self.btn_b = tk.Button(control_frame, text="选择新版本/文书 B", command=self.load_file_b)
        self.btn_b.grid(row=1, column=0, padx=5, pady=5)
        self.label_b = tk.Label(control_frame, text="未选择文件", fg="gray")
        self.label_b.grid(row=1, column=1, sticky="w", padx=5)

        # 对比按钮
        self.btn_compare = tk.Button(control_frame, text="开始比对", command=self.compare_docs, bg="#007AFF", fg="black", font=("Arial", 12, "bold"))
        self.btn_compare.grid(row=0, column=2, rowspan=2, padx=20, ipadx=10, ipady=10)

        # --- 结果显示区 ---
        result_frame = tk.Frame(root, padx=10, pady=10)
        result_frame.pack(fill=tk.BOTH, expand=True)

        tk.Label(result_frame, text="比对结果 (红色=A中有B中无, 绿色=B中有A中无):").pack(anchor="w")
        
        # 使用 ScrolledText 显示带有颜色的文本
        self.text_area = scrolledtext.ScrolledText(result_frame, font=("Menlo", 12), wrap=tk.WORD)
        self.text_area.pack(fill=tk.BOTH, expand=True)

        # 配置颜色标签
        self.text_area.tag_config("deleted", foreground="red", background="#ffe6e6") # 删除的内容
        self.text_area.tag_config("added", foreground="green", background="#e6ffe6") # 新增的内容
        self.text_area.tag_config("common", foreground="black") # 相同的内容
        self.text_area.tag_config("info", foreground="blue") # 系统提示

    def load_file_a(self):
        filename = filedialog.askopenfilename(filetypes=[("Word Documents", "*.docx")])
        if filename:
            self.file_path_a = filename
            self.label_a.config(text=os.path.basename(filename), fg="black")

    def load_file_b(self):
        filename = filedialog.askopenfilename(filetypes=[("Word Documents", "*.docx")])
        if filename:
            self.file_path_b = filename
            self.label_b.config(text=os.path.basename(filename), fg="black")

    def extract_text_from_docx(self, path):
        """读取docx中的所有段落文本"""
        try:
            doc = docx.Document(path)
            full_text = []
            for para in doc.paragraphs:
                # 过滤掉空行，减少干扰，也可以保留
                if para.text.strip():
                    full_text.append(para.text)
            return full_text
        except Exception as e:
            messagebox.showerror("错误", f"无法读取文件: {path}\n原因: {e}")
            return None

    def compare_docs(self):
        if not self.file_path_a or not self.file_path_b:
            messagebox.showwarning("提示", "请先选择两个文件！")
            return

        text_a = self.extract_text_from_docx(self.file_path_a)
        text_b = self.extract_text_from_docx(self.file_path_b)

        if text_a is None or text_b is None:
            return

        self.text_area.delete(1.0, tk.END) # 清空显示区
        self.text_area.insert(tk.END, "正在比对...\n\n", "info")

        # 使用 difflib 进行比对
        d = difflib.Differ()
        # 将列表展平成带换行符的字符串进行比对，或者逐行比对
        # 这里为了更细致，我们基于段落进行比对
        
        diff = list(d.compare(text_a, text_b))

        self.text_area.delete(1.0, tk.END) # 清空提示

        has_diff = False
        for line in diff:
            code = line[:2]
            content = line[2:] + "\n\n" # 增加换行使得段落分明

            if code == "  ": # 没变
                self.text_area.insert(tk.END, content, "common")
            elif code == "- ": # A有，B没有 (删除了)
                self.text_area.insert(tk.END, content, "deleted")
                has_diff = True
            elif code == "+ ": # B有，A没有 (新增了)
                self.text_area.insert(tk.END, content, "added")
                has_diff = True
            elif code == "? ": # 辅助提示行，通常忽略
                continue
        
        if not has_diff:
            messagebox.showinfo("结果", "两份文书的主体文字内容完全一致！")

if __name__ == "__main__":
    root = tk.Tk()
    app = DocDiffApp(root)
    root.mainloop()
