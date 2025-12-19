import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext
from tkinter import ttk
import os
import difflib
import logic  # 导入逻辑模块

class WordDiffApp:
    def __init__(self, root):
        self.root = root
        self.root.title("WordDiff - Word比对助手")
        self.root.geometry("1100x850")
        
        self.file_path_a = ""
        self.file_path_b = ""

        self._setup_ui()
        self.update_tag_style()

    def _setup_ui(self):
        """初始化 UI 组件布局"""
        # --- 顶部控制面板 ---
        control_frame = tk.Frame(self.root, padx=15, pady=15)
        control_frame.pack(fill=tk.X)
        btn_config = {"padx": 10, "pady": 5}

        # 文件 A 选择区
        self.btn_a = tk.Button(control_frame, text="选择旧版本 (A)", command=self.load_file_a, **btn_config)
        self.btn_a.grid(row=0, column=0, sticky="w")
        self.label_a = tk.Label(control_frame, text="未选择文件", fg="#666")
        self.label_a.grid(row=0, column=1, sticky="w", padx=10)

        # 文件 B 选择区
        self.btn_b = tk.Button(control_frame, text="选择新版本 (B)", command=self.load_file_b, **btn_config)
        self.btn_b.grid(row=1, column=0, sticky="w", pady=(10, 0))
        self.label_b = tk.Label(control_frame, text="未选择文件", fg="#666")
        self.label_b.grid(row=1, column=1, sticky="w", padx=10, pady=(10, 0))

        # --- 右侧功能区 ---
        action_frame = tk.Frame(control_frame)
        action_frame.grid(row=0, column=2, rowspan=2, padx=30, sticky="e")

        # 1. 粒度选择
        tk.Label(action_frame, text="比对粒度：", font=("Arial", 12)).pack(anchor="w")
        self.mode_var = tk.StringVar()
        self.mode_combo = ttk.Combobox(action_frame, textvariable=self.mode_var, state="readonly", width=18)
        self.mode_combo['values'] = ("智能模式 (句子+阈值)", "精准模式 (纯单词)", "宏观模式 (段落)")
        self.mode_combo.current(0)
        self.mode_combo.pack(pady=(0, 5))

        # 2. 修订模式处理
        tk.Label(action_frame, text="修订读取：", font=("Arial", 12)).pack(anchor="w")
        self.revision_mode_var = tk.StringVar()
        self.rev_combo = ttk.Combobox(action_frame, textvariable=self.revision_mode_var, state="readonly", width=18)
        self.rev_combo['values'] = ("接受所有 (最终版)", "拒绝所有 (原始版)")
        self.rev_combo.current(0) # 默认接受
        self.rev_combo.pack(pady=(0, 5))

        # 3. 高亮开关
        self.highlight_var = tk.BooleanVar(value=True) 
        self.chk_highlight = tk.Checkbutton(action_frame, text="开启背景高亮", 
                                            variable=self.highlight_var, 
                                            command=self.update_tag_style,
                                            font=("Arial", 11))
        self.chk_highlight.pack(anchor="w", pady=(5, 10))

        # 开始按钮
        self.btn_compare = tk.Button(action_frame, text="开始比对", command=self.compare_docs, 
                                     bg="#007AFF", fg="white", font=("Arial", 13, "bold"), width=15)
        self.btn_compare.pack()

        # --- 底部结果显示区 ---
        result_frame = tk.Frame(self.root, padx=10, pady=5)
        result_frame.pack(fill=tk.BOTH, expand=True)

        # 图例
        legend_frame = tk.Frame(result_frame)
        legend_frame.pack(anchor="w", pady=(0, 5))
        self._create_legend(legend_frame)

        # 文本框
        self.text_area = scrolledtext.ScrolledText(
            result_frame, font=("Georgia", 14), wrap=tk.WORD, padx=10, pady=10
        )
        self.text_area.pack(fill=tk.BOTH, expand=True)

    def _create_legend(self, parent):
        tk.Label(parent, text="图例：", font=("Arial", 10, "bold")).pack(side=tk.LEFT)
        tk.Label(parent, text="[删除]", fg="#FF3B30", font=("Arial", 10, "overstrike")).pack(side=tk.LEFT, padx=5)
        tk.Label(parent, text="[新增]", fg="#009900", font=("Arial", 10)).pack(side=tk.LEFT, padx=5)
        tk.Label(parent, text="[↵ 换行符]", fg="#999", font=("Arial", 10)).pack(side=tk.LEFT, padx=5)

    def update_tag_style(self):
        """根据开关状态切换高亮样式"""
        use_bg = self.highlight_var.get()
        if use_bg:
            # 模式 A: 背景高亮 (视觉强烈)
            self.text_area.tag_config("deleted", background="#FFEEEE", foreground="#CC0000", overstrike=True, font=("Georgia", 14))
            self.text_area.tag_config("added", background="#EEFFEE", foreground="#006600", font=("Georgia", 14))
        else:
            # 模式 B: 文字高亮 (清爽)
            self.text_area.tag_config("deleted", background="", foreground="#FF3B30", overstrike=True, font=("Georgia", 14))
            self.text_area.tag_config("added", background="", foreground="#009900", font=("Georgia", 14))

        self.text_area.tag_config("info", foreground="#007AFF") 
        self.text_area.tag_config("common", foreground="") 

    def load_file_a(self):
        filename = filedialog.askopenfilename(filetypes=[("Word Documents", "*.docx")])
        if filename:
            self.file_path_a = filename
            # 调用 logic 模块检查修订
            has_rev = logic.check_revisions(filename)
            self._update_file_label(self.label_a, filename, has_rev)
            if has_rev: self._show_revision_warning("文件 A")

    def load_file_b(self):
        filename = filedialog.askopenfilename(filetypes=[("Word Documents", "*.docx")])
        if filename:
            self.file_path_b = filename
            has_rev = logic.check_revisions(filename)
            self._update_file_label(self.label_b, filename, has_rev)
            if has_rev: self._show_revision_warning("文件 B")

    def _update_file_label(self, label, path, has_rev):
        text = os.path.basename(path)
        if has_rev: label.config(text=text + " (⚠️ 含修订)", fg="#FF9500")
        else: label.config(text=text, fg="black")

    def _show_revision_warning(self, filename_tag):
        messagebox.showwarning("检测到修订", f"{filename_tag} 包含未接受的修订。\n请在右侧选择读取模式：\n- 接受所有：比对最终效果\n- 拒绝所有：比对原始效果")

    def insert_visual(self, text, tag):
        """可视化处理：将换行符替换为 '↵' 符号"""
        if "\n" in text and (tag == "deleted" or tag == "added"):
            for char in text:
                if char == "\n":
                    self.text_area.insert(tk.END, "↵", tag)
                    self.text_area.insert(tk.END, "\n", "common")
                else:
                    self.text_area.insert(tk.END, char, tag)
        else:
            self.text_area.insert(tk.END, text, tag)

    def compare_docs(self):
        if not self.file_path_a or not self.file_path_b:
            messagebox.showwarning("提示", "请先选择两个文件。")
            return
            
        self.text_area.delete(1.0, tk.END)
        self.text_area.insert(tk.END, "正在处理...\n", "info")
        self.root.update_idletasks()
        
        mode = self.mode_var.get()
        # 获取修订模式: "accept" or "reject"
        rev_mode_str = self.revision_mode_var.get()
        rev_mode = "accept" if "接受" in rev_mode_str else "reject"

        self.text_area.delete(1.0, tk.END)
        
        # 将 rev_mode 传给具体的执行函数
        if "宏观模式" in mode: self.run_paragraph_mode(rev_mode)
        elif "精准模式" in mode: self.run_word_mode(rev_mode)
        else: self.run_smart_mode(rev_mode)

    # --- 比对执行逻辑 (桥接 logic 和 UI) ---
    
    def run_smart_mode(self, rev_mode):
        # 传递 rev_mode 给 logic
        text_a = logic.get_doc_content(self.file_path_a, mode=rev_mode)
        text_b = logic.get_doc_content(self.file_path_b, mode=rev_mode)
        if not text_a or not text_b: return

        sents_a = logic.split_sentences_smart(text_a)
        sents_b = logic.split_sentences_smart(text_b)
        
        # 使用 autojunk=False 防止常见句被误判
        matcher = difflib.SequenceMatcher(None, sents_a, sents_b, autojunk=False)

        for tag, i1, i2, j1, j2 in matcher.get_opcodes():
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
                # 计算文本相似度 (去除换行符影响)
                ratio = difflib.SequenceMatcher(None, str_a.strip(), str_b.strip()).ratio()

                if ratio < 0.5:
                    # 差异太大，视为整段重写
                    self.insert_visual(str_a, "deleted")
                    if not str_a.endswith('\n'): self.text_area.insert(tk.END, "\n")
                    self.insert_visual(str_b, "added")
                    if not str_b.endswith('\n'): self.text_area.insert(tk.END, "\n")
                else:
                    # 差异较小，进行微调比对
                    self.diff_words_in_text(str_a, str_b)

    def run_word_mode(self, rev_mode):
        text_a = logic.get_doc_content(self.file_path_a, mode=rev_mode)
        text_b = logic.get_doc_content(self.file_path_b, mode=rev_mode)
        if not text_a or not text_b: return
        self.diff_words_in_text(text_a, text_b)

    def run_paragraph_mode(self, rev_mode):
        paras_a = logic.get_doc_paragraphs(self.file_path_a, mode=rev_mode)
        paras_b = logic.get_doc_paragraphs(self.file_path_b, mode=rev_mode)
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

    def diff_words_in_text(self, text_a, text_b):
        words_a = logic.tokenize_words(text_a)
        words_b = logic.tokenize_words(text_b)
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
