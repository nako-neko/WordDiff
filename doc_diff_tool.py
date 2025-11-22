import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext
import docx
import difflib
import re
import os

class DocDiffApp:
    def __init__(self, root):
        self.root = root
        self.root.title("DocDiff - 文书比对助手")
        self.root.geometry("1000x800")
        
        # 变量存储
        self.file_path_a = ""
        self.file_path_b = ""

        # --- 顶部控制面板 ---
        control_frame = tk.Frame(root, padx=15, pady=15)
        control_frame.pack(fill=tk.X)

        btn_config = {"padx": 10, "pady": 5}

        # 文件 A
        self.btn_a = tk.Button(control_frame, text="选择旧版本 (文书 A)", command=self.load_file_a, **btn_config)
        self.btn_a.grid(row=0, column=0, sticky="w")
        self.label_a = tk.Label(control_frame, text="未选择文件")
        self.label_a.grid(row=0, column=1, sticky="w", padx=10)

        # 文件 B
        self.btn_b = tk.Button(control_frame, text="选择新版本 (文书 B)", command=self.load_file_b, **btn_config)
        self.btn_b.grid(row=1, column=0, sticky="w", pady=(10, 0))
        self.label_b = tk.Label(control_frame, text="未选择文件")
        self.label_b.grid(row=1, column=1, sticky="w", padx=10, pady=(10, 0))

        # 比对按钮
        self.btn_compare = tk.Button(control_frame, text="开始智能比对", command=self.compare_docs, 
                                     bg="#007AFF", fg="white", font=("Arial", 13, "bold"))
        self.btn_compare.grid(row=0, column=2, rowspan=2, padx=30, ipadx=15, ipady=10)

        # --- 结果显示区 ---
        result_frame = tk.Frame(root, padx=10, pady=5)
        result_frame.pack(fill=tk.BOTH, expand=True)

        # 图例说明 (使用系统默认颜色)
        legend_frame = tk.Frame(result_frame)
        legend_frame.pack(anchor="w", pady=(0, 5))
        tk.Label(legend_frame, text="图例：", font=("Arial", 10, "bold")).pack(side=tk.LEFT)
        tk.Label(legend_frame, text="[删除部分]", fg="#FF3B30", font=("Arial", 10, "overstrike")).pack(side=tk.LEFT, padx=5)
        tk.Label(legend_frame, text="[新增部分]", fg="#34C759", font=("Arial", 10, "bold")).pack(side=tk.LEFT, padx=5)
        
        # 文本显示框
        # 移除 bg/fg 强制设置，让其跟随系统 (macOS Dark Mode 下会自动变黑底白字)
        self.text_area = scrolledtext.ScrolledText(
            result_frame, 
            font=("Georgia", 14), 
            wrap=tk.WORD,
            padx=10,
            pady=10
        )
        self.text_area.pack(fill=tk.BOTH, expand=True)

        # 颜色标签配置 (适配深色/浅色模式的高对比度颜色)
        # 删除：亮红色 + 删除线
        self.text_area.tag_config("deleted", foreground="#FF3B30", overstrike=True) 
        # 新增：亮绿色 + 粗体 (不使用背景色，以免深色模式下刺眼)
        self.text_area.tag_config("added", foreground="#34C759", font=("Georgia", 14, "bold"))
        # 普通：系统默认颜色 (不设置 foreground，自动黑或白)
        self.text_area.tag_config("common") 
        # 提示：蓝色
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

    def get_text_content(self, path):
        """读取docx，返回合并后的全文"""
        try:
            doc = docx.Document(path)
            # 用换行符连接所有非空段落
            return "\n".join([p.text for p in doc.paragraphs if p.text.strip()])
        except Exception as e:
            messagebox.showerror("错误", f"读取文件失败: {path}\n{e}")
            return None

    def split_sentences(self, text):
        """
        简单的分句逻辑：匹配 . ! ? 后面跟空格的情况
        保留标点符号在句子中
        """
        # 这个正则会在保留分隔符的情况下切分
        parts = re.split(r'([.!?]\s+)', text)
        sentences = []
        current = ""
        for part in parts:
            current += part
            # 如果部分是以分隔符结尾，或者是最后一部分，就作为一个句子
            if re.search(r'[.!?]\s+$', part) or part == parts[-1]:
                if current.strip():
                    sentences.append(current)
                current = ""
        return sentences

    def tokenize_words(self, text):
        """分词：保留单词、标点和空格"""
        return re.findall(r'\w+|[^\w\s]|\s+', text)

    def diff_words_in_sentence(self, sent_a, sent_b):
        """在两个相似句子内部进行单词级比对"""
        words_a = self.tokenize_words(sent_a)
        words_b = self.tokenize_words(sent_b)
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

    def compare_docs(self):
        if not self.file_path_a or not self.file_path_b:
            messagebox.showwarning("提示", "请先选择两个文件。")
            return

        full_text_a = self.get_text_content(self.file_path_a)
        full_text_b = self.get_text_content(self.file_path_b)

        if full_text_a is None or full_text_b is None:
            return

        # 1. 清屏并显示状态
        self.text_area.delete(1.0, tk.END)
        self.text_area.insert(tk.END, "正在分析句子结构并比对...\n\n", "info")
        self.root.update_idletasks() # 强制界面刷新，显示提示文字

        # 2. 预处理：分句
        # 如果文书没有标点，或者换行就是一句，这里可能会有些影响，但通常文书都有标点
        sents_a = self.split_sentences(full_text_a)
        sents_b = self.split_sentences(full_text_b)

        # 3. 句子级比对
        sent_matcher = difflib.SequenceMatcher(None, sents_a, sents_b)
        
        # 4. 再次清屏，准备输出结果 (修复提示文字残留问题)
        self.text_area.delete(1.0, tk.END)

        for tag, i1, i2, j1, j2 in sent_matcher.get_opcodes():
            # 获取涉及的句子列表
            block_a = sents_a[i1:i2]
            block_b = sents_b[j1:j2]
            
            if tag == 'equal':
                for s in block_a:
                    self.text_area.insert(tk.END, s, "common")
            
            elif tag == 'delete':
                for s in block_a:
                    self.text_area.insert(tk.END, s, "deleted")
                    self.text_area.insert(tk.END, "\n") # 额外换行增加可读性
            
            elif tag == 'insert':
                for s in block_b:
                    self.text_area.insert(tk.END, s, "added")
                    self.text_area.insert(tk.END, "\n")

            elif tag == 'replace':
                # 核心逻辑：逐句检查相似度
                # 注意：replace 可能是 n 句变成了 m 句，这里简单起见，把块拼起来对比
                # 更好的做法是尝试在块内找最佳匹配，但 SequenceMatcher 已经尽力匹配了
                # 所以我们直接对比整个块的文本
                
                str_block_a = "".join(block_a)
                str_block_b = "".join(block_b)
                
                ratio = difflib.SequenceMatcher(None, str_block_a, str_block_b).ratio()
                
                # 阈值 0.5：如果相似度小于 50%，视为完全重写
                if ratio < 0.5:
                    self.text_area.insert(tk.END, str_block_a, "deleted")
                    self.text_area.insert(tk.END, "\n")
                    self.text_area.insert(tk.END, str_block_b, "added")
                    self.text_area.insert(tk.END, "\n")
                else:
                    # 相似度高，说明是微调，进入单词级比对
                    self.diff_words_in_sentence(str_block_a, str_block_b)

if __name__ == "__main__":
    root = tk.Tk()
    app = DocDiffApp(root)
    root.mainloop()
