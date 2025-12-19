import tkinter as tk
from gui import WordDiffApp

if __name__ == "__main__":
    # 创建根窗口
    root = tk.Tk()
    # 初始化应用
    app = WordDiffApp(root)
    # 进入主循环
    root.mainloop()
