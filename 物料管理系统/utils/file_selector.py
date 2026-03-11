import os
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import pandas as pd
import traceback


class FileSelector:
    def __init__(self, main_app):
        self.main_app = main_app
        self.root = main_app.root
        self.file_window = None
        self.file_path_var = None
        self.hint_label = None

    def show_file_selection(self):
        """显示文件选择窗口"""
        try:
            # 创建文件选择窗口
            self.file_window = tk.Toplevel(self.root)
            self.file_window.title("选择Excel文件")
            self.file_window.geometry("500x250")

            # 设置窗口属性
            self.file_window.transient(self.root)
            self.file_window.grab_set()

            # 强制窗口显示并置前
            self.file_window.lift()
            self.file_window.focus_force()

            # 设置窗口永远在最前（临时）
            self.file_window.attributes('-topmost', True)
            self.file_window.after(100, lambda: self.file_window.attributes('-topmost', False))

            # 居中显示
            self.file_window.update_idletasks()
            width = 500
            height = 250
            x = (self.file_window.winfo_screenwidth() // 2) - (width // 2)
            y = (self.file_window.winfo_screenheight() // 2) - (height // 2)
            self.file_window.geometry(f'{width}x{height}+{x}+{y}')

            # 主容器
            main_container = tk.Frame(self.file_window, bg='lightblue', relief=tk.RAISED, bd=2)
            main_container.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)

            # 标题
            title_label = tk.Label(main_container, text="请选择数据文件",
                                   font=('Arial', 16, 'bold'), bg='lightblue')
            title_label.pack(pady=20)

            # 文件路径显示
            self.file_path_var = tk.StringVar()
            path_entry = tk.Entry(main_container, textvariable=self.file_path_var,
                                  width=40, state='readonly', bg='white')
            path_entry.pack(pady=10)

            # 按钮框架
            btn_frame = tk.Frame(main_container, bg='lightblue')
            btn_frame.pack(pady=20)

            browse_btn = tk.Button(btn_frame, text="浏览",
                                   command=self.browse_file, width=10,
                                   bg='#e0e0e0', relief=tk.RAISED)
            browse_btn.pack(side=tk.LEFT, padx=5)

            confirm_btn = tk.Button(btn_frame, text="确认",
                                    command=self.confirm_file, width=10,
                                    bg='#e0e0e0', relief=tk.RAISED)
            confirm_btn.pack(side=tk.LEFT, padx=5)

            quit_btn = tk.Button(btn_frame, text="退出",
                                 command=self.quit_app, width=10,
                                 bg='#e0e0e0', relief=tk.RAISED)
            quit_btn.pack(side=tk.LEFT, padx=5)

            # 提示标签
            self.hint_label = tk.Label(main_container, text="", fg='red', bg='lightblue')
            self.hint_label.pack()

            # 强制更新窗口
            self.file_window.update()

            # 添加窗口关闭事件处理
            self.file_window.protocol("WM_DELETE_WINDOW", self.on_file_window_close)

        except Exception as e:
            traceback.print_exc()
            messagebox.showerror("错误", f"创建文件选择窗口失败：{str(e)}")

    def quit_app(self):
        """退出应用程序"""
        self.root.quit()
        self.root.destroy()

    def on_file_window_close(self):
        """处理文件选择窗口关闭事件"""
        self.quit_app()

    def browse_file(self):
        """浏览文件"""
        try:
            file_path = filedialog.askopenfilename(
                title="选择Excel文件",
                filetypes=[("Excel files", "*.xlsx *.xls"), ("All files", "*.*")]
            )
            if file_path:
                self.file_path_var.set(file_path)
                if os.path.exists(file_path):
                    self.hint_label.config(text="", foreground='red')
                else:
                    self.hint_label.config(text="文件不存在，请重新选择", foreground='red')
        except Exception as e:
            traceback.print_exc()

    def confirm_file(self):
        """确认选择的文件"""
        file_path = self.file_path_var.get().strip()

        if not file_path:
            self.hint_label.config(text="请选择文件！", foreground='red')
            return

        if not os.path.exists(file_path):
            self.hint_label.config(text="文件不存在！", foreground='red')
            return

        try:
            required_sheets = ['仓库总台账', '低值易耗总台账', '入库清单', '出库清单', '数据引用表格']
            excel_file = pd.ExcelFile(file_path)
            available_sheets = excel_file.sheet_names

            missing_sheets = [sheet for sheet in required_sheets if sheet not in available_sheets]
            if missing_sheets:
                self.hint_label.config(
                    text=f"文件缺少以下工作表：{', '.join(missing_sheets)}",
                    foreground='red'
                )
                return

            # 关闭文件选择窗口，设置主程序的文件路径
            self.file_window.destroy()
            self.main_app.set_excel_file(file_path)

        except Exception as e:
            self.hint_label.config(text=f"文件读取失败：{str(e)}", foreground='red')