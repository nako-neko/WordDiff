import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext
from tkinter import ttk
import docx
from docx.oxml.ns import qn 
import difflib
import re
import os

class WordDiffApp:  # 修改类名
    def __init__(self, root):
        self.root = root
        self.root.title("WordDiff - 文书比对助手") # 修改标题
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

        # 2. 高亮开关
        self.highlight_var = tk.BooleanVar(value=True) 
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
        tk.Label(legend_frame, text="[新增]", fg="#009900", font=("Arial", 10)).pack(side=tk.LEFT, padx=5)
        tk.Label(legend_frame, text="[↵ 换行符]", fg="#999", font=("Arial", 10)).pack(side=tk.LEFT, padx=5)

        self.text_area = scrolledtext.ScrolledText(
            result_frame, 
            font=("Georgia", 14), 
            wrap=tk.WORD,
            padx=10, pady=10
        )
        self.text_area.pack(fill=tk.BOTH, expand=True)

        self.update_tag_style()

    def update_tag_style(self):
        use_bg = self.highlight_var.get()
        if use_bg:
            # 模式 A: 强力高亮
            self.text_area.tag_config("deleted", background="#FFEEEE", foreground="#CC0000", overstrike=True, font=("Georgia", 14))
            self.text_area.tag_config("added", background="#EEFFEE", foreground="#006600", font=("Georgia", 14))
        else:
            # 模式 B: 清爽模式
            self.text_area.tag_config("deleted", background="", foreground="#FF3B30", overstrike=True, font=("Georgia", 14))
            self.text_area.tag_config("added", background="", foreground="#009900", font=("Georgia", 14))

        self.text_area.tag_config("info", foreground="#007AFF") 
        self.text_area.tag_config("common", foreground="") 
        self.text_area.tag_config("warning", foreground="#FF9500", font=("Georgia", 12, "italic"))

    def check_revisions(self, path, label_widget):
        """检查是否有修订模式痕迹，仅用于提示，不做逻辑处理"""
        try:
            doc = docx.Document(path)
            body_element = doc._element.body
            xml_str = body_element.xml
            has_ins = "<w:ins " in xml_str
            has_del = "<w:del " in xml_str
            
            status_text = os.path.basename(path)
            if has_ins or has_del:
                label_widget.config(text=status_text + " (⚠️ 含修订)", fg="#FF9500")
                return True
            else:
                label_widget.config(text=status_text, fg="black")
                return False
        except Exception:
            label_widget.config(text=os.path.basename(path), fg="black")
            return False

    def get_para_text_final_view(self, paragraph):
        """
        【核心修复】
        手动解析段落 XML，实现“接受所有修订”的视图。
        逻辑：
        1. 遇到 <w:del> (删除的内容) -> 跳过。
        2. 遇到 <w:ins> (新增的内容) -> 读取里面的 <w:t>。
        3. 遇到 普通 <w:r> -> 读取里面的 <w:t>。
        """
        text = ""
        # 遍历段落下的所有子元素
        for child in paragraph._element:
            # 获取标签名，格式通常是 {http://schemas.openxmlformats.org...}tagname
            tag = child.tag
            
            # 1. 如果是删除 <w:del>，直接忽略，不读取其中内容
            if tag == qn('w:del'):
                continue
            
            # 2. 如果是插入 <w:ins> 或 普通片段 <w:r> 或 超链接 <w:hyperlink>
            # 我们需要深入这些节点内部去找文本 <w:t>
            # child.iter(qn('w:t')) 会找到该节点下所有的文本节点
            for text_node in child.iter(qn('w:t')):
                if text_node.text:
                    text += text_node.text
                    
        return text

    def get_text_content(self, path):
        try:
            doc = docx.Document(path)
            # 使用新函数逐段读取
            return "\n".join([self.get_para_text_final_view(p) for p in doc.paragraphs if self.get_para_text_final_view(p).strip()])
        except Exception as e:
            messagebox.showerror("错误", f"读取文件失败: {path}\n{e}")
            return None

    def get_paragraphs(self, path):
        try:
            doc = docx.Document(path)
            # 使用新函数返回列表
            return [self.get_para_text_final_view(p) for p in doc.paragraphs if self.get_para_text_final_view(p).strip()]
        except Exception as e:
            messagebox.showerror("错误", f"读取文件失败: {path}\n{e}")
            return None

    # --- 以下辅助函数保持不变 ---
    def load_file_a(self):
        filename = filedialog.askopenfilename(filetypes=[("Word Documents", "*.docx")])
        if filename:
            self.file_path_a = filename
            has_rev = self.check_revisions(filename, self.label_a)
            if has_rev:
                messagebox.showwarning("检测到修订", "文件 A 包含未接受的修订。\n程序将强制读取所有【新增内容】，忽略【删除内容】\n即模拟‘接受所有修订’后的状态。")

    def load_file_b(self):
        filename = filedialog.askopenfilename(filetypes=[("Word Documents", "*.docx")])
        if filename:
            self.file_path_b = filename
            has_rev = self.check_revisions(filename, self.label_b)
            if has_rev:
                messagebox.showwarning("检测到修订", "文件 B 包含未接受的修订。\n程序将强制读取所有【新增内容】，忽略【删除内容】。")

    def tokenize_words(self, text):
        return re.findall(r'\w+|[^\w\s]|\n+|[ \t]+', text)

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
        if "\n" in text and (tag == "deleted" or tag == "added"):
            for char in text:
                if char == "\n":
                    self.text_area.insert(tk.END, "↵", tag)
                    self.text_area.insert(tk.END, "\n", "common")
                else:
                    self.text_area.insert(tk.END, char, tag)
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
