import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext
from tkinter import ttk  # 引入ttk控件库(下拉菜单)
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
        tk.Label(legend_frame, text="[↵ 换行符]", fg="#999", font=("Arial", 10)).pack(side=tk.LEFT, padx=5)

        self.text_area = scrolledtext.ScrolledText(
            result_frame, 
            font=("Georgia", 14), 
            wrap=tk.WORD,
            padx=10, pady=10
        )
        self.text_area.pack(fill=tk.BOTH, expand=True)

        # 颜色配置
        self.text_area.tag_config("deleted", foreground="#FF3B30", overstrike=True) 
        self.text_area.tag_config("added", foreground="#34C759", font=("Georgia", 14))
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
            # 必须用 "\n" 连接，确保原始换行信息存在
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
        分步切分逻辑 (修复版)：
        1. 先按换行符 \n 切分，确保 \n 独立。
        2. 再按标点切分，但此时只匹配 [ \t] 而不匹配换行。
        """
        # 步骤1: 先把换行符单独切出来
        # 例子: "Hi.\nBye." -> ['Hi.', '\n', 'Bye.']
        primary_chunks = re.split(r'(\n+)', text)
        
        final_sentences = []
        
        for chunk in primary_chunks:
            # 如果这一块是纯换行符，直接加入
            if re.match(r'^\n+$', chunk):
                final_sentences.append(chunk)
                continue
                
            # 如果是空字符串，跳过
            if not chunk:
                continue
                
            # 步骤2: 对非换行内容，进行标点切分
            # 正则：匹配 .!? 后面跟空格(不含换行)或字符串结尾
            # [ \t]* 表示只匹配水平空白，不匹配 \n
            pattern = r'([.!?]+[ \t]*)'
            
            parts = re.split(pattern, chunk)
            
            current_sent = ""
            for part in parts:
                current_sent += part
                # 如果这一部分是以标点+空格结尾的，说明一句结束了
                # 或者是原文最后一部分
                if re.search(r'[.!?]+[ \t]*$', part) or part == parts[-1]:
                    if current_sent: # 不添加空 Token
                        final_sentences.append(current_sent)
                    current_sent = ""
                    
            if current_sent:
                final_sentences.append(current_sent)

        return final_sentences

    # --- UI 辅助函数：可视化换行 ---
    def insert_visual(self, text, tag):
        """如果是换行符且有变化，显示可视化符号"""
        if text.strip() == "" and "\n" in text:
            # 如果是纯换行符，且被删除或新增
            if tag == "deleted" or tag == "added":
                # 插入一个可视化的回车符号，再换行
                self.text_area.insert(tk.END, "↵", tag)
                self.text_area.insert(tk.END, "\n", "common") # 保持排版，但不带颜色
            else:
                self.text_area.insert(tk.END, text, tag)
        else:
            self.text_area.insert(tk.END, text, tag)

    def run_smart_mode(self):
        """智能模式：句子切分 + 相似度阈值"""
        text_a = self.get_text_content(self.file_path_a)
        text_b = self.get_text_content(self.file_path_b)
        if not text_a or not text_b: return

        # 1. 切分句子 (含换行处理)
        sents_a = self.split_sentences_smart(text_a)
        sents_b = self.split_sentences_smart(text_b)

        # # --- 【新增日志】在这里打印切分结果 ---
        # print("----- Debug Log: 文书 A 的切分结果 -----")
        # print(sents_a) 
        # print("----- Debug Log: 文书 B 的切分结果 -----")
        # print(sents_b)
        # print("---------------------------------------")
        # # ----------------------------------------

        # 2. 句子列表比对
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
                # 检查相似度
                str_a = "".join(block_a)
                str_b = "".join(block_b)
                # 计算相似度时，去除换行符影响，只比对文字
                ratio = difflib.SequenceMatcher(None, str_a.strip(), str_b.strip()).ratio()

                if ratio < 0.5:
                    # 差异大
                    self.insert_visual(str_a, "deleted")
                    if not str_a.endswith('\n'): self.text_area.insert(tk.END, "\n")
                    self.insert_visual(str_b, "added")
                    if not str_b.endswith('\n'): self.text_area.insert(tk.END, "\n")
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
            if tag == 'equal': self.insert_visual(frag_a, "common")
            elif tag == 'replace':
                self.insert_visual(frag_a, "deleted")
                self.insert_visual(frag_b, "added")
            elif tag == 'delete': self.insert_visual(frag_a, "deleted")
            elif tag == 'insert': self.insert_visual(frag_b, "added")

    # 宏观和精准模式也稍微更新一下 insert 方法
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
        self.text_area.delete(1.0, tk.END) # 清除提示

        if "宏观模式" in mode:
            self.run_paragraph_mode()
        elif "精准模式" in mode:
            self.run_word_mode()
        else:
            self.run_smart_mode()

if __name__ == "__main__":
    root = tk.Tk()
    app = WordDiffApp(root)
    root.mainloop()
