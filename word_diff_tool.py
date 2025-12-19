import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext
from tkinter import ttk
import docx
import difflib
import re
import os

class WordDiffApp:
    def __init__(self, root):
        self.root = root
        self.root.title("WordDiff - Word比对助手")
        self.root.geometry("1100x850")
        
        self.file_path_a = ""
        self.file_path_b = ""

        # --- 顶部控制面板 ---
        control_frame = tk.Frame(root, padx=15, pady=15)
        control_frame.pack(fill=tk.X)

        btn_config = {"padx": 10, "pady": 5}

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

        # --- 功能区 ---
        action_frame = tk.Frame(control_frame)
        action_frame.grid(row=0, column=2, rowspan=2, padx=30, sticky="e")

        # 1. 粒度选择
        tk.Label(action_frame, text="比对粒度：", font=("Arial", 12)).pack(anchor="w")
        self.mode_var = tk.StringVar()
        self.mode_combo = ttk.Combobox(action_frame, textvariable=self.mode_var, state="readonly", width=18)
        self.mode_combo['values'] = ("智能模式 (句子+阈值)", "精准模式 (纯单词)", "宏观模式 (段落)")
        self.mode_combo.current(0)
        self.mode_combo.pack(pady=(2, 5))

        # 2. 高亮开关 (新增)
        self.highlight_var = tk.BooleanVar(value=True) # 默认开启
        # command=self.update_tag_style 绑定点击事件，点一下立刻变色
        self.chk_highlight = tk.Checkbutton(action_frame, text="开启背景高亮", 
                                            variable=self.highlight_var, 
                                            command=self.update_tag_style,
                                            font=("Arial", 11))
        self.chk_highlight.pack(anchor="w", pady=(0, 10))

        # 3. 开始按钮
        self.btn_compare = tk.Button(action_frame, text="开始比对", command=self.compare_docs, 
                                     bg="#007AFF", fg="white", font=("Arial", 13, "bold"), width=15)
        self.btn_compare.pack()

        # --- 结果显示区 ---
        result_frame = tk.Frame(root, padx=10, pady=5)
        result_frame.pack(fill=tk.BOTH, expand=True)

        legend_frame = tk.Frame(result_frame)
        legend_frame.pack(anchor="w", pady=(0, 5))
        tk.Label(legend_frame, text="图例：", font=("Arial", 10, "bold")).pack(side=tk.LEFT)
        tk.Label(legend_frame, text="[删除]", fg="#FF3B30", font=("Arial", 10, "overstrike")).pack(side=tk.LEFT, padx=5)
        tk.Label(legend_frame, text="[新增]", fg="#34C759", font=("Arial", 10, "bold")).pack(side=tk.LEFT, padx=5)
        tk.Label(legend_frame, text="[↵ 换行符]", fg="#999", font=("Arial", 10)).pack(side=tk.LEFT, padx=5)

        self.text_area = scrolledtext.ScrolledText(
            result_frame, 
            font=("Georgia", 14), 
            wrap=tk.WORD,
            padx=10, pady=10
        )
        self.text_area.pack(fill=tk.BOTH, expand=True)

        # 初始化 Tag 样式
        self.update_tag_style()

    def update_tag_style(self):
        """
        核心功能：动态切换高亮样式
        不需要重新读取文件或重新比对，直接修改 Text 组件的 tag 配置
        """
        use_bg = self.highlight_var.get()

        if use_bg:
            # === 模式 A: 强力高亮 (背景色) ===
            # 删除：浅红背景 + 深红文字 + 删除线
            self.text_area.tag_config("deleted", background="#FFEEEE", foreground="#CC0000", overstrike=True, font=("Georgia", 14))
            # 新增：浅绿背景 + 深绿文字
            self.text_area.tag_config("added", background="#EEFFEE", foreground="#006600", font=("Georgia", 14))
        else:
            # === 模式 B: 清爽模式 (仅文字颜色) ===
            # 删除：红色文字 + 删除线 (背景透明)
            self.text_area.tag_config("deleted", background="", foreground="#FF3B30", overstrike=True, font=("Georgia", 14))
            # 新增：绿色文字 (背景透明)
            self.text_area.tag_config("added", background="", foreground="#34C759", font=("Georgia", 14))

        # 公共样式
        self.text_area.tag_config("info", foreground="#007AFF") 
        self.text_area.tag_config("common", foreground="") # 默认颜色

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

    def get_text_content(self, path):
        try:
            doc = docx.Document(path)
            return "\n".join([p.text for p in doc.paragraphs if p.text.strip()])
        except Exception as e:
            messagebox.showerror("错误", f"读取文件失败: {path}\n{e}")
            return None

    def get_paragraphs(self, path):
        try:
            doc = docx.Document(path)
            return [p.text for p in doc.paragraphs if p.text.strip()]
        except Exception as e:
            messagebox.showerror("错误", f"读取文件失败: {path}\n{e}")
            return None

    def tokenize_words(self, text):
        return re.findall(r'\w+|[^\w\s]|\s+', text)

    def split_sentences_smart(self, text):
        primary_chunks = re.split(r'(\n+)', text)
        final_sentences = []
        for chunk in primary_chunks:
            if re.match(r'^\n+$', chunk):
                final_sentences.append(chunk)
                continue
            if not chunk: continue
            pattern = r'([.!?]+[ \t]*)'
            parts = re.split(pattern, chunk)
            current_sent = ""
            for part in parts:
                current_sent += part
                if re.search(r'[.!?]+[ \t]*$', part) or part == parts[-1]:
                    if current_sent: final_sentences.append(current_sent)
                    current_sent = ""
            if current_sent: final_sentences.append(current_sent)
        return final_sentences

    def insert_visual(self, text, tag):
        if text.strip() == "" and "\n" in text:
            if tag == "deleted" or tag == "added":
                self.text_area.insert(tk.END, "↵", tag)
                self.text_area.insert(tk.END, "\n", "common")
            else:
                self.text_area.insert(tk.END, text, tag)
        else:
            self.text_area.insert(tk.END, text, tag)

    def run_smart_mode(self):
        text_a = self.get_text_content(self.file_path_a)
        text_b = self.get_text_content(self.file_path_b)
        if not text_a or not text_b: return

        sents_a = self.split_sentences_smart(text_a)
        sents_b = self.split_sentences_smart(text_b)
        
        sent_matcher = difflib.SequenceMatcher(None, sents_a, sents_b, autojunk=False)

        for tag, i1, i2, j1, j2 in sent_matcher.get_opcodes():
            block_a = sents_a[i1:i2]
            block_b = sents_b[j1:j2]

            if tag == 'equal':
                for s in block_a: self.insert_visual(s, "common")
            elif tag == 'delete':
                for s in block_a: self.insert_visual(s, "deleted")
            elif tag == 'insert':
                for s in block_b: self.insert_visual(s, "added")
            elif tag == 'replace':
                str_a = "".join(block_a)
                str_b = "".join(block_b)
                ratio = difflib.SequenceMatcher(None, str_a.strip(), str_b.strip()).ratio()

                if ratio < 0.5:
                    self.insert_visual(str_a, "deleted")
                    if not str_a.endswith('\n'): self.text_area.insert(tk.END, "\n")
                    self.insert_visual(str_b, "added")
                    if not str_b.endswith('\n'): self.text_area.insert(tk.END, "\n")
                else:
                    self.diff_words_in_text(str_a, str_b)

    def diff_words_in_text(self, text_a, text_b):
        words_a = self.tokenize_words(text_a)
        words_b = self.tokenize_words(text_b)
        matcher = difflib.SequenceMatcher(None, words_a, words_b)
        for tag, i1, i2, j1, j2 in matcher.get_opcodes():
            frag_a = "".join(words_a[i1:i2])
            frag_b = "".join(words_b[j1:j2])
            if tag == 'equal': self.insert_visual(frag_a, "common")
            elif tag == 'replace':
                self.insert_visual(frag_a, "deleted")
                self.insert_visual(frag_b, "added")
            elif tag == 'delete': self.insert_visual(frag_a, "deleted")
            elif tag == 'insert': self.insert_visual(frag_b, "added")

    def run_paragraph_mode(self):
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
                for p in paras_a[i1:i2]: self.text_area.insert(tk.END, p + "\n\n", "deleted")
                for p in paras_b[j1:j2]: self.text_area.insert(tk.END, p + "\n\n", "added")

    def run_word_mode(self):
        text_a = self.get_text_content(self.file_path_a)
        text_b = self.get_text_content(self.file_path_b)
        if not text_a or not text_b: return
        self.diff_words_in_text(text_a, text_b)

    def compare_docs(self):
        if not self.file_path_a or not self.file_path_b:
            messagebox.showwarning("提示", "请先选择两个文件。")
            return
        self.text_area.delete(1.0, tk.END)
        self.text_area.insert(tk.END, "正在处理...\n", "info")
        self.root.update_idletasks()
        
        mode = self.mode_var.get()
        self.text_area.delete(1.0, tk.END)
        
        if "宏观模式" in mode: self.run_paragraph_mode()
        elif "精准模式" in mode: self.run_word_mode()
        else: self.run_smart_mode()

if __name__ == "__main__":
    root = tk.Tk()
    app = WordDiffApp(root)
    root.mainloop()
