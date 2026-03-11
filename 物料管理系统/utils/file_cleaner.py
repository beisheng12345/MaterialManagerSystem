import tkinter as tk
from tkinter import messagebox, ttk
from openpyxl import load_workbook
from openpyxl.styles import Alignment
import threading

class FileCleaner:
    """文件内容整理类"""

    def __init__(self, main_app):
        self.main_app = main_app
        # 需要处理的工作表列表及其配置
        self.sheets_config = {
            '仓库总台账': {'header_row': 4, 'data_start_row': 5, 'has_name_col': True, 'keep_top_rows': 4},
            '低值易耗总台账': {'header_row': 4, 'data_start_row': 5, 'has_name_col': True, 'keep_top_rows': 4},
            '数据引用表格': {'header_row': 1, 'data_start_row': 2, 'has_name_col': True, 'keep_top_rows': 1},
            '入库清单': {'header_row': 1, 'data_start_row': 2, 'has_name_col': True, 'keep_top_rows': 1},
            '出库清单': {'header_row': 1, 'data_start_row': 2, 'has_name_col': True, 'keep_top_rows': 1}
        }
        self.progress_window = None
        self.progress_bar = None
        self.status_label = None

    def _show_progress_window(self):
        """显示进度窗口"""
        self.progress_window = tk.Toplevel(self.main_app.root)
        self.progress_window.title("数据整理中")
        self.progress_window.geometry("400x150")
        self.progress_window.transient(self.main_app.root)  # 设置为父窗口的临时窗口
        self.progress_window.grab_set()  # 模态窗口
        self.progress_window.resizable(False, False)

        # 居中显示
        self.progress_window.update_idletasks()
        width = self.progress_window.winfo_width()
        height = self.progress_window.winfo_height()
        x = (self.progress_window.winfo_screenwidth() // 2) - (width // 2)
        y = (self.progress_window.winfo_screenheight() // 2) - (height // 2)
        self.progress_window.geometry(f'{width}x{height}+{x}+{y}')

        # 提示信息
        ttk.Label(self.progress_window,
                  text="正在整理数据，请稍候...",
                  font=('微软雅黑', 12)).pack(pady=20)

        # 进度条
        self.progress_bar = ttk.Progressbar(self.progress_window,
                                            mode='indeterminate',
                                            length=300)
        self.progress_bar.pack(pady=10)
        self.progress_bar.start(10)  # 开始动画

        # 状态标签
        self.status_label = ttk.Label(self.progress_window,
                                      text="正在处理...",
                                      font=('微软雅黑', 9))
        self.status_label.pack(pady=5)

        # 更新窗口
        self.progress_window.update()

    def _close_progress_window(self):
        """关闭进度窗口"""
        if self.progress_window:
            if self.progress_bar:
                self.progress_bar.stop()
            self.progress_window.destroy()
            self.progress_window = None
            self.progress_bar = None
            self.status_label = None

    def _update_status(self, message):
        """更新状态信息"""
        if self.status_label:
            self.status_label.config(text=message)
            self.status_label.update()

    def clean_excel_data(self):
        """清理Excel数据：删除物料名称为空的行"""
        if not self.main_app.check_file_exists():
            return

        # 询问用户确认
        result = messagebox.askyesno("确认", "此操作将删除所有物料名称为空的行，是否继续？")
        if not result:
            return

        # 在新线程中执行清理操作，避免界面卡顿
        threading.Thread(target=self._perform_cleaning, daemon=True).start()

    def _perform_cleaning(self):
        """执行清理操作（在后台线程中运行）"""
        try:
            # 显示进度窗口
            self.main_app.root.after(0, self._show_progress_window)
            '''
            # 备份原文件
            self.main_app.root.after(0, lambda: self._update_status("正在备份原文件..."))
            backup_path = self.main_app.excel_file.replace('.xlsx',
                                                           f'_backup_{datetime.now().strftime("%Y%m%d_%H%M%S")}.xlsx')
            shutil.copy2(self.main_app.excel_file, backup_path)
            '''
            # 加载工作簿
            self.main_app.root.after(0, lambda: self._update_status("正在加载Excel文件..."))
            wb = load_workbook(self.main_app.excel_file)

            cleaned_count = 0
            total_deleted = 0
            total_sheets = len(self.sheets_config)
            current_sheet = 0

            for sheet_name, config in self.sheets_config.items():
                current_sheet += 1
                self.main_app.root.after(0, lambda s=sheet_name, c=current_sheet, t=total_sheets:
                self._update_status(f"正在处理 [{s}] ({c}/{t})..."))

                if sheet_name in wb.sheetnames:
                    try:
                        ws = wb[sheet_name]

                        # 获取表头行
                        header_row = config['header_row']
                        headers = [cell.value for cell in ws[header_row]]

                        # 查找物料名称列
                        if '物料名称' in headers and config['has_name_col']:
                            name_col = headers.index('物料名称') + 1

                            # 获取数据起始行和需要保留的顶部行数
                            data_start_row = config['data_start_row']
                            keep_top_rows = config['keep_top_rows']

                            # 收集需要保留的数据行（从数据起始行开始）
                            rows_to_keep = []
                            deleted_count = 0

                            # 从数据起始行开始检查
                            for row in range(data_start_row, ws.max_row + 1):
                                cell_value = ws.cell(row=row, column=name_col).value
                                if cell_value and str(cell_value).strip():
                                    rows_to_keep.append(row)
                                else:
                                    deleted_count += 1

                            # 如果有需要删除的行
                            if deleted_count > 0:
                                # 先保存顶部固定行（不删除，也不修改）
                                top_rows_data = []
                                for row in range(1, keep_top_rows + 1):
                                    row_data = []
                                    for col in range(1, ws.max_column + 1):
                                        row_data.append(ws.cell(row=row, column=col).value)
                                    top_rows_data.append(row_data)

                                # 保存需要保留的数据行
                                data_rows_data = []
                                for row in rows_to_keep:
                                    row_data = []
                                    for col in range(1, ws.max_column + 1):
                                        row_data.append(ws.cell(row=row, column=col).value)
                                    data_rows_data.append(row_data)

                                # 清空整个工作表
                                ws.delete_rows(1, ws.max_row)

                                # 重新写入顶部固定行
                                for i, row_data in enumerate(top_rows_data, start=1):
                                    for col, value in enumerate(row_data, start=1):
                                        cell = ws.cell(row=i, column=col, value=value)
                                        # 设置单元格居中显示
                                        cell.alignment = Alignment(horizontal='center', vertical='center')

                                # 重新写入数据行
                                for i, row_data in enumerate(data_rows_data, start=keep_top_rows + 1):
                                    for col, value in enumerate(row_data, start=1):
                                        cell = ws.cell(row=i, column=col, value=value)
                                        # 设置单元格居中显示
                                        cell.alignment = Alignment(horizontal='center', vertical='center')

                                # 更新序号（如果存在序号列）
                                if '序号' in headers:
                                    serial_col = headers.index('序号') + 1
                                    # 从数据起始行开始重新编号
                                    for idx, row in enumerate(range(keep_top_rows + 1, ws.max_row + 1), start=1):
                                        cell = ws.cell(row=row, column=serial_col, value=idx)
                                        cell.alignment = Alignment(horizontal='center', vertical='center')

                                cleaned_count += 1
                                total_deleted += deleted_count

                    except Exception as e:
                        # 单个工作表处理失败，继续处理下一个
                        print(f"处理工作表 {sheet_name} 时出错：{str(e)}")
                        pass

            # 保存工作簿
            self.main_app.root.after(0, lambda: self._update_status("正在保存文件..."))
            wb.save(self.main_app.excel_file)

            # 短暂延迟后关闭进度窗口
            self.main_app.root.after(500, self._close_progress_window)

            # 在状态栏显示完成信息
            if total_deleted > 0:
                self.main_app.root.after(0, lambda: self.main_app.status_label.config(
                    text=f"数据整理完成：已删除 {total_deleted} 行空数据"))
            else:
                self.main_app.root.after(0, lambda: self.main_app.status_label.config(
                    text="数据整理完成：没有找到需要清理的空数据"))

        except Exception as e:
            # 关闭进度窗口
            self.main_app.root.after(0, self._close_progress_window)
            # 显示错误信息
            self.main_app.root.after(0, lambda: messagebox.showerror("错误", f"数据整理失败：{str(e)}"))

    def clean_single_sheet(self, sheet_name):
        """清理指定工作表的数据"""
        if not self.main_app.check_file_exists():
            return False

        try:
            # 加载工作簿
            wb = load_workbook(self.main_app.excel_file)

            if sheet_name not in wb.sheetnames:
                return False

            if sheet_name not in self.sheets_config:
                return False

            ws = wb[sheet_name]
            config = self.sheets_config[sheet_name]

            # 获取表头行
            header_row = config['header_row']
            headers = [cell.value for cell in ws[header_row]]

            # 查找物料名称列
            if '物料名称' not in headers or not config['has_name_col']:
                return False

            name_col = headers.index('物料名称') + 1
            data_start_row = config['data_start_row']
            keep_top_rows = config['keep_top_rows']

            # 收集需要保留的数据行
            rows_to_keep = []
            deleted_count = 0

            for row in range(data_start_row, ws.max_row + 1):
                cell_value = ws.cell(row=row, column=name_col).value
                if cell_value and str(cell_value).strip():
                    rows_to_keep.append(row)
                else:
                    deleted_count += 1

            # 如果有需要删除的行
            if deleted_count > 0:
                # 保存顶部固定行
                top_rows_data = []
                for row in range(1, keep_top_rows + 1):
                    row_data = []
                    for col in range(1, ws.max_column + 1):
                        row_data.append(ws.cell(row=row, column=col).value)
                    top_rows_data.append(row_data)

                # 保存需要保留的数据行
                data_rows_data = []
                for row in rows_to_keep:
                    row_data = []
                    for col in range(1, ws.max_column + 1):
                        row_data.append(ws.cell(row=row, column=col).value)
                    data_rows_data.append(row_data)

                # 清空整个工作表
                ws.delete_rows(1, ws.max_row)

                # 重新写入顶部固定行
                for i, row_data in enumerate(top_rows_data, start=1):
                    for col, value in enumerate(row_data, start=1):
                        cell = ws.cell(row=i, column=col, value=value)
                        cell.alignment = Alignment(horizontal='center', vertical='center')

                # 重新写入数据行
                for i, row_data in enumerate(data_rows_data, start=keep_top_rows + 1):
                    for col, value in enumerate(row_data, start=1):
                        cell = ws.cell(row=i, column=col, value=value)
                        cell.alignment = Alignment(horizontal='center', vertical='center')

                # 更新序号
                if '序号' in headers:
                    serial_col = headers.index('序号') + 1
                    for idx, row in enumerate(range(keep_top_rows + 1, ws.max_row + 1), start=1):
                        cell = ws.cell(row=row, column=serial_col, value=idx)
                        cell.alignment = Alignment(horizontal='center', vertical='center')

                # 保存工作簿
                wb.save(self.main_app.excel_file)
                return deleted_count
            else:
                return 0

        except Exception as e:
            print(f"清理工作表 {sheet_name} 时出错：{str(e)}")
            return False
















