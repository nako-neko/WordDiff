import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext
from tkinter import ttk  # 引入ttk控件库(下拉菜单)
import docx
import difflib
import re
import os

class DocDiffApp:
    def __init__(self, root):
        self.root = root
        self.root.title("DocDiff - 文书比对助手")
        self.root.geometry("1100x850") #稍微加宽一点
        
        self.file_path_a = ""
        self.file_path_b = ""

        # --- 顶部控制面板 ---
        control_frame = tk.Frame(root, padx=15, pady=15)
        control_frame.pack(fill=tk.X)

        btn_config = {"padx": 10, "pady": 5}

        # 第一行：文件选择
        # 文件 A
        self.btn_a = tk.Button(control_frame, text="选择旧版本 (A)", command=self.load_file_a, **btn_config)
        self.btn_a.grid(row=0, column=0, sticky="w")
        self.label_a = tk.Label(control_frame, text="未选择文件", fg="#666")
        self.label_a.grid(row=0, column=1, sticky="w", padx=10)

        # 文件 B
        self.btn_b = tk.Button(control_frame, text="选择新版本 (B)", command=self.load_file_b, **btn_config)
        self.btn_b.grid(row=1, column=0, sticky="w", pady=(10, 0))
        self.label_b = tk.Label(control_frame, text="未选择文件", fg="#666")
        self.label_b.grid(row=1, column=1, sticky="w", padx=10, pady=(10, 0))

        # --- 功能区：模式选择与开始按钮 ---
        # 我们把它们放在右侧，或者单独一行
        action_frame = tk.Frame(control_frame)
        action_frame.grid(row=0, column=2, rowspan=2, padx=30, sticky="e")

        # 模式选择标签
        tk.Label(action_frame, text="比对粒度：", font=("Arial", 12)).pack(anchor="w")
        
        # 下拉菜单 (Combobox)
        self.mode_var = tk.StringVar()
        self.mode_combo = ttk.Combobox(action_frame, textvariable=self.mode_var, state="readonly", width=18)
        self.mode_combo['values'] = ("智能模式 (句子+阈值)", "精准模式 (纯单词)", "宏观模式 (段落)")
        self.mode_combo.current(0) # 默认选第一个
        self.mode_combo.pack(pady=(2, 10))

        # 开始按钮
        self.btn_compare = tk.Button(action_frame, text="开始比对", command=self.compare_docs, 
                                     bg="#007AFF", fg="white", font=("Arial", 13, "bold"), width=15)
        self.btn_compare.pack()

        # --- 结果显示区 ---
        result_frame = tk.Frame(root, padx=10, pady=5)
        result_frame.pack(fill=tk.BOTH, expand=True)

        # 图例
        legend_frame = tk.Frame(result_frame)
        legend_frame.pack(anchor="w", pady=(0, 5))
        tk.Label(legend_frame, text="图例：", font=("Arial", 10, "bold")).pack(side=tk.LEFT)
        tk.Label(legend_frame, text="[删除]", fg="#FF3B30", font=("Arial", 10, "overstrike")).pack(side=tk.LEFT, padx=5)
        tk.Label(legend_frame, text="[新增]", fg="#34C759", font=("Arial", 10, "bold")).pack(side=tk.LEFT, padx=5)
        
        # 文本框
        self.text_area = scrolledtext.ScrolledText(
            result_frame, 
            font=("Georgia", 14), 
            wrap=tk.WORD,
            padx=10, pady=10
        )
        self.text_area.pack(fill=tk.BOTH, expand=True)

        # 标签配置
        self.text_area.tag_config("deleted", foreground="#FF3B30", overstrike=True) 
        self.text_area.tag_config("added", foreground="#34C759", font=("Georgia", 14, "bold"))
        self.text_area.tag_config("info", foreground="#007AFF") 

    def load_file_a(self):
        filename = filedialog.askopenfilename(filetypes=[("Word Documents", "*.docx")])
        if filename:
            self.file_path_a = filename
            self.label_a.config(text=os.path.basename(filename))

    def load_file_b(self):
        filename = filedialog.askopenfilename(filetypes=[("Word Documents", "*.docx")])
        if filename:
            self.file_path_b = filename
            self.label_b.config(text=os.path.basename(filename))

    # --- 核心工具函数 ---

    def get_text_content(self, path):
        """读取docx，返回合并后的全文字符串"""
        try:
            doc = docx.Document(path)
            # 过滤空段落，用换行符连接
            return "\n".join([p.text for p in doc.paragraphs if p.text.strip()])
        except Exception as e:
            messagebox.showerror("错误", f"读取文件失败: {path}\n{e}")
            return None

    def get_paragraphs(self, path):
        """读取docx，返回段落列表"""
        try:
            doc = docx.Document(path)
            return [p.text for p in doc.paragraphs if p.text.strip()]
        except Exception as e:
            messagebox.showerror("错误", f"读取文件失败: {path}\n{e}")
            return None

    def tokenize_words(self, text):
        return re.findall(r'\w+|[^\w\s]|\s+', text)

    def split_sentences_smart(self, text):
        """
        修复版分句：
        将 [.!?] 以及 [换行符] 都视为切分点。
        这样句子在不同段落也能被识别为同一句。
        """
        # 正则含义：以 . ! ? 或者 \n 进行分割，且保留分割符
        # \n+ 匹配一个或多个换行
        parts = re.split(r'([.!?]+\s+|\n+)', text)
        sentences = []
        current = ""
        for part in parts:
            current += part
            # 如果当前部分包含分隔符，或者是最后一部分
            if re.search(r'([.!?]+\s+|\n+)$', part) or part == parts[-1]:
                if current.strip():
                    sentences.append(current)
                current = ""
        return sentences

    # --- 三种比对逻辑 ---

    def run_paragraph_mode(self):
        """宏观模式：以段落为单位比对"""
        paras_a = self.get_paragraphs(self.file_path_a)
        paras_b = self.get_paragraphs(self.file_path_b)
        if not paras_a or not paras_b: return

        matcher = difflib.SequenceMatcher(None, paras_a, paras_b)
        for tag, i1, i2, j1, j2 in matcher.get_opcodes():
            if tag == 'equal':
                for p in paras_a[i1:i2]: self.text_area.insert(tk.END, p + "\n\n", "common")
            elif tag == 'delete':
                for p in paras_a[i1:i2]: self.text_area.insert(tk.END, p + "\n\n", "deleted")
            elif tag == 'insert':
                for p in paras_b[j1:j2]: self.text_area.insert(tk.END, p + "\n\n", "added")
            elif tag == 'replace':
                # 段落模式下，Replace 直接整段标红/绿，不纠结细节
                for p in paras_a[i1:i2]: self.text_area.insert(tk.END, p + "\n\n", "deleted")
                for p in paras_b[j1:j2]: self.text_area.insert(tk.END, p + "\n\n", "added")

    def run_word_mode(self):
        """精准模式：全文当作一个长字符串，按单词比对"""
        text_a = self.get_text_content(self.file_path_a)
        text_b = self.get_text_content(self.file_path_b)
        if not text_a or not text_b: return

        # 全文切词
        words_a = self.tokenize_words(text_a)
        words_b = self.tokenize_words(text_b)

        matcher = difflib.SequenceMatcher(None, words_a, words_b)
        for tag, i1, i2, j1, j2 in matcher.get_opcodes():
            frag_a = "".join(words_a[i1:i2])
            frag_b = "".join(words_b[j1:j2])
            if tag == 'equal':
                self.text_area.insert(tk.END, frag_a, "common")
            elif tag == 'replace':
                self.text_area.insert(tk.END, frag_a, "deleted")
                self.text_area.insert(tk.END, frag_b, "added")
            elif tag == 'delete':
                self.text_area.insert(tk.END, frag_a, "deleted")
            elif tag == 'insert':
                self.text_area.insert(tk.END, frag_b, "added")

    def run_smart_mode(self):
        """智能模式：句子切分 + 相似度阈值"""
        text_a = self.get_text_content(self.file_path_a)
        text_b = self.get_text_content(self.file_path_b)
        if not text_a or not text_b: return

        # 1. 切分句子 (含换行处理)
        sents_a = self.split_sentences_smart(text_a)
        sents_b = self.split_sentences_smart(text_b)

        # 2. 句子列表比对
        sent_matcher = difflib.SequenceMatcher(None, sents_a, sents_b)

        for tag, i1, i2, j1, j2 in sent_matcher.get_opcodes():
            block_a = sents_a[i1:i2]
            block_b = sents_b[j1:j2]

            if tag == 'equal':
                for s in block_a: self.text_area.insert(tk.END, s, "common")
            elif tag == 'delete':
                for s in block_a: self.text_area.insert(tk.END, s, "deleted")
            elif tag == 'insert':
                for s in block_b: self.text_area.insert(tk.END, s, "added")
            elif tag == 'replace':
                # 检查相似度
                str_a = "".join(block_a)
                str_b = "".join(block_b)
                ratio = difflib.SequenceMatcher(None, str_a, str_b).ratio()

                if ratio < 0.5:
                    # 差异大，整段替换
                    self.text_area.insert(tk.END, str_a, "deleted")
                    self.text_area.insert(tk.END, "\n") # 视觉分隔
                    self.text_area.insert(tk.END, str_b, "added")
                    self.text_area.insert(tk.END, "\n")
                else:
                    # 差异小，单词级比对
                    self.diff_words_in_text(str_a, str_b)
    
    def diff_words_in_text(self, text_a, text_b):
        """辅助函数：纯文本的单词比对"""
        words_a = self.tokenize_words(text_a)
        words_b = self.tokenize_words(text_b)
        matcher = difflib.SequenceMatcher(None, words_a, words_b)
        for tag, i1, i2, j1, j2 in matcher.get_opcodes():
            frag_a = "".join(words_a[i1:i2])
            frag_b = "".join(words_b[j1:j2])
            if tag == 'equal': self.text_area.insert(tk.END, frag_a, "common")
            elif tag == 'replace':
                self.text_area.insert(tk.END, frag_a, "deleted")
                self.text_area.insert(tk.END, frag_b, "added")
            elif tag == 'delete': self.text_area.insert(tk.END, frag_a, "deleted")
            elif tag == 'insert': self.text_area.insert(tk.END, frag_b, "added")

    def compare_docs(self):
        if not self.file_path_a or not self.file_path_b:
            messagebox.showwarning("提示", "请先选择两个文件。")
            return

        self.text_area.delete(1.0, tk.END)
        self.text_area.insert(tk.END, "正在处理...\n", "info")
        self.root.update_idletasks()

        mode = self.mode_var.get()
        self.text_area.delete(1.0, tk.END) # 清除提示

        if "宏观模式" in mode:
            self.run_paragraph_mode()
        elif "精准模式" in mode:
            self.run_word_mode()
        else:
            self.run_smart_mode()

if __name__ == "__main__":
    root = tk.Tk()
    app = DocDiffApp(root)
    root.mainloop()
