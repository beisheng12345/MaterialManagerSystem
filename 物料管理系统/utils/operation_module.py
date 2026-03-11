import tkinter as tk
from tkinter import ttk, messagebox
from openpyxl import load_workbook
from openpyxl.styles import Alignment

class CommitWorker:
    """提交工作线程"""

    def __init__(self, main_app, parent_window=None):
        self.main_app = main_app
        self.parent_window = parent_window
        self.loading = None
        self.progress = None
        self.status_label = None

    def show_loading(self):
        """显示加载窗口"""
        if not self.parent_window:
            return

        self.loading = tk.Toplevel(self.parent_window)
        self.loading.title("请稍候")
        self.loading.transient(self.parent_window)
        self.loading.grab_set()
        self.loading.geometry("350x150")
        self.loading.resizable(False, False)

        self.loading.update_idletasks()
        x = (self.loading.winfo_screenwidth() // 2) - (350 // 2)
        y = (self.loading.winfo_screenheight() // 2) - (150 // 2)
        self.loading.geometry(f'+{x}+{y}')

        ttk.Label(self.loading, text="正在提交数据到Excel...",
                  font=('微软雅黑', 10)).pack(pady=15)

        self.progress = ttk.Progressbar(self.loading, mode='indeterminate', length=300)
        self.progress.pack(pady=10)
        self.progress.start(10)

        self.status_label = ttk.Label(self.loading, text="准备提交...", font=('微软雅黑', 9))
        self.status_label.pack(pady=5)

    def update_status(self, message):
        """更新状态"""
        if self.status_label:
            self.status_label.config(text=message)
            self.status_label.update()

    def close_loading(self):
        """关闭加载窗口"""
        if self.loading:
            self.loading.destroy()

    def commit(self):
        """执行提交操作"""
        error = None
        try:
            if self.parent_window:
                self.parent_window.after(0, self.show_loading)

            # 获取队列数据
            operation_queue = self.main_app.operation_queue

            # 调试信息
            print("队列数据:", operation_queue)

            # 检查是否有数据
            total_count = self._get_total_count(operation_queue)
            print(f"总记录数: {total_count}")

            if total_count == 0:
                if self.parent_window:
                    self.parent_window.after(0, self.close_loading)
                    self.parent_window.after(0, lambda: messagebox.showinfo("提示", "没有需要提交的数据"))
                return

            wb = load_workbook(self.main_app.excel_file)

            # 提交入库清单
            if operation_queue['入库清单']:
                self._commit_inventory_sheet(wb, '入库清单', operation_queue['入库清单'])

            # 提交出库清单
            if operation_queue['出库清单']:
                self._commit_inventory_sheet(wb, '出库清单', operation_queue['出库清单'])

            # 提交仓库总台账
            if self._has_ledger_updates(operation_queue, '仓库总台账'):
                self._commit_ledger_sheet(wb, '仓库总台账', operation_queue['仓库总台账'])

            # 提交低值易耗总台账
            if self._has_ledger_updates(operation_queue, '低值易耗总台账'):
                self._commit_ledger_sheet(wb, '低值易耗总台账', operation_queue['低值易耗总台账'])

            # 保存文件
            if self.parent_window:
                self.parent_window.after(0, lambda: self.update_status("正在保存Excel文件..."))

            wb.save(self.main_app.excel_file)
            wb.close()

            # 刷新缓存
            if self.parent_window:
                self.parent_window.after(0, lambda: self.update_status("正在刷新缓存..."))

            self.main_app.refresh_cache()
            self.main_app.clear_queue()

            if self.parent_window:
                self.parent_window.after(0, self.close_loading)
                self.parent_window.after(0, lambda: messagebox.showinfo("成功",
                                                                        f"数据提交完成！\n共处理 {total_count} 条记录"))

        except Exception as e:
            error = str(e)
            print(f"提交错误: {error}")  # 调试信息
            if self.parent_window:
                self.parent_window.after(0, self.close_loading)
                self.parent_window.after(0, lambda err=error: messagebox.showerror("错误", f"提交失败：{err}"))

    def _has_ledger_updates(self, operation_queue, sheet_name):
        """检查台账是否有更新"""
        if sheet_name not in operation_queue:
            return False
        queue = operation_queue[sheet_name]
        return len(queue.get('new_rows', [])) > 0 or len(queue.get('updates', {})) > 0

    def _get_total_count(self, operation_queue):
        """获取总记录数"""
        total = 0
        total += len(operation_queue.get('入库清单', []))
        total += len(operation_queue.get('出库清单', []))

        warehouse = operation_queue.get('仓库总台账', {})
        total += len(warehouse.get('new_rows', []))
        total += len(warehouse.get('updates', {}))

        consumable = operation_queue.get('低值易耗总台账', {})
        total += len(consumable.get('new_rows', []))
        total += len(consumable.get('updates', {}))

        return total

    def _commit_inventory_sheet(self, wb, sheet_name, data_list):
        """提交清单类工作表"""
        if self.parent_window:
            self.parent_window.after(0, lambda name=sheet_name: self.update_status(f"正在写入{name}..."))

        ws = wb[sheet_name]
        headers = [cell.value for cell in ws[1]]

        last_row = self.main_app.get_sheet_last_row(sheet_name)
        current_row = last_row + 1
        center_alignment = Alignment(horizontal='center', vertical='center')

        for data in data_list:
            for key, value in data.items():
                if key in headers:
                    col = headers.index(key) + 1
                    cell = ws.cell(row=current_row, column=col, value=value)
                    cell.alignment = center_alignment
            current_row += 1

    def _commit_ledger_sheet(self, wb, sheet_name, queue_data):
        """提交台账类工作表"""
        if self.parent_window:
            self.parent_window.after(0, lambda name=sheet_name: self.update_status(f"正在写入{name}..."))

        ws = wb[sheet_name]
        headers = [cell.value for cell in ws[4]]
        center_alignment = Alignment(horizontal='center', vertical='center')

        new_rows = queue_data.get('new_rows', [])
        updates = queue_data.get('updates', {})

        # 处理新增物料
        if new_rows:
            last_row = self.main_app.get_sheet_last_row(sheet_name)
            current_row = last_row + 1

            for new_row_data in new_rows:
                for key, value in new_row_data.items():
                    if value is not None and key in headers:
                        col = headers.index(key) + 1
                        cell = ws.cell(row=current_row, column=col, value=value)
                        cell.alignment = center_alignment
                self._calculate_ledger_fields(ws, headers, current_row, new_row_data)

                # 更新缓存中的物料行号
                material_name = new_row_data.get('物料名称')
                if material_name:
                    self.main_app.cache_manager.update_material_row(sheet_name, material_name, current_row)

                current_row += 1

        # 处理更新物料
        if updates:
            for material_name, update_data in updates.items():
                row = self.main_app.get_material_row(sheet_name, material_name)
                if not row:
                    # 如果在缓存中找不到，尝试在Excel中查找
                    name_col = headers.index('物料名称') + 1
                    for r in range(5, ws.max_row + 1):
                        cell_value = ws.cell(row=r, column=name_col).value
                        if cell_value and str(cell_value).strip() == material_name:
                            row = r
                            break

                if row:
                    for key, value in update_data.items():
                        if value is not None and key in headers:
                            col = headers.index(key) + 1
                            cell = ws.cell(row=row, column=col, value=value)
                            cell.alignment = center_alignment
                    self._recalculate_ledger(ws, headers, row)

    def _calculate_ledger_fields(self, ws, headers, row, data):
        """计算台账字段（新增物料时）"""
        try:
            initial_qty = float(data.get('初期总数量', 0) or 0)
            in_qty = float(data.get('入库数量', 0) or 0)
            out_qty = float(data.get('出库数量', 0) or 0)
            price = float(data.get('单价', 0) or 0)

            remain_qty = initial_qty + in_qty - out_qty
            total_price = price * remain_qty

            if '剩余总数量' in headers:
                col = headers.index('剩余总数量') + 1
                cell = ws.cell(row=row, column=col, value=remain_qty)
                cell.alignment = Alignment(horizontal='center', vertical='center')

            if '总价' in headers:
                col = headers.index('总价') + 1
                cell = ws.cell(row=row, column=col, value=total_price)
                cell.alignment = Alignment(horizontal='center', vertical='center')
        except Exception as e:
            print(f"计算台账字段失败：{e}")

    def _recalculate_ledger(self, ws, headers, row):
        """重新计算台账（更新物料时）"""
        try:
            initial_col = headers.index('初期总数量') + 1
            in_col = headers.index('入库数量') + 1
            out_col = headers.index('出库数量') + 1
            price_col = headers.index('单价') + 1
            remain_col = headers.index('剩余总数量') + 1
            amount_col = headers.index('总价') + 1

            initial_qty = ws.cell(row=row, column=initial_col).value or 0
            in_qty = ws.cell(row=row, column=in_col).value or 0
            out_qty = ws.cell(row=row, column=out_col).value or 0
            price = ws.cell(row=row, column=price_col).value or 0

            # 转换为浮点数
            try:
                initial_qty = float(initial_qty)
                in_qty = float(in_qty)
                out_qty = float(out_qty)
                price = float(price)
            except (ValueError, TypeError):
                initial_qty = 0
                in_qty = 0
                out_qty = 0
                price = 0

            remain_qty = initial_qty + in_qty - out_qty
            total_price = price * remain_qty

            center_alignment = Alignment(horizontal='center', vertical='center')
            ws.cell(row=row, column=remain_col, value=remain_qty).alignment = center_alignment
            ws.cell(row=row, column=amount_col, value=total_price).alignment = center_alignment
        except Exception as e:
            print(f"重新计算台账失败：{e}")


class OperationModule:
    def __init__(self, main_app):
        self.main_app = main_app
        self.root = main_app.root

    def get_sheet_name(self, sheet_type):
        """根据sheet类型获取实际sheet名称"""
        return '仓库总台账' if sheet_type == 'warehouse' else '低值易耗总台账'

    def save_in_to_cache(self, entries, sheet_type, main_app):
        """保存入库数据到缓存"""
        # 获取数据
        in_date = entries['date'].get().strip()
        mat_type = entries['type'].get().strip()
        mat_name = entries['name'].get().strip()
        mat_code = entries['code'].get().strip()
        mat_model = entries['model'].get().strip()
        unit = entries['unit'].get().strip()
        initial_qty = entries['initial_qty'].get().strip()
        in_qty = entries['quantity'].get().strip()
        location = entries['location'].get().strip()
        price = entries['price'].get().strip()
        warning_qty = entries['warning'].get().strip()
        limit_qty = entries['limit'].get().strip()
        remark = entries['remark'].get("1.0", tk.END).strip()

        # 必填项检查
        required_fields = {
            '入库日期': in_date,
            '物料编码': mat_code,
            '物料名称': mat_name,
            '入库数量': in_qty,
        }

        missing_fields = [name for name, value in required_fields.items() if not value]
        if missing_fields:
            messagebox.showwarning("警告", f"请填写以下必填字段：{', '.join(missing_fields)}")
            return False, None

        try:
            initial_qty = float(initial_qty) if initial_qty else 0
            in_qty = float(in_qty) if in_qty else 0
            price = float(price) if price else 0
            warning_qty = float(warning_qty) if warning_qty else 0
            limit_qty = float(limit_qty) if limit_qty else 0

            # 准备入库清单数据
            inventory_data = {
                '入库日期': in_date,
                '物料编码': mat_code,
                '物料名称': mat_name,
                '入库数量': in_qty,
                '单位': unit,
            }

            # 添加到缓存队列
            new_serial = main_app.add_to_queue('入库清单', inventory_data)

            # 准备总台账数据
            sheet_name = self.get_sheet_name(sheet_type)
            existing_row = main_app.get_material_row(sheet_name, mat_name)

            if existing_row:
                ledger_data = {
                    '物料名称': mat_name,
                    '入库数量': in_qty,
                    '单价': price if price > 0 else None,
                }
                if remark:
                    ledger_data['备注'] = remark
            else:
                ledger_data = {
                    '物料名称': mat_name,
                    '物料编码': mat_code,
                    '物料类型': mat_type,
                    '物料型号': mat_model,
                    '单位': unit,
                    '仓位': location,
                    '初期总数量': initial_qty,
                    '入库数量': in_qty,
                    '单价': price,
                    '预警数量': warning_qty,
                    '极限库存': limit_qty,
                    '备注': remark
                }

            main_app.add_to_queue(sheet_name, ledger_data)

            # 调试信息
            print(f"已添加入库数据到缓存: {mat_name}, 序号: {new_serial}")

            return True, new_serial

        except Exception as e:
            messagebox.showerror("错误", f"保存失败：{str(e)}")
            return False, None

    def save_out_to_cache(self, entries, sheet_type, main_app):
        """保存出库数据到缓存"""
        out_date = entries['date'].get().strip()
        mat_name = entries['name'].get().strip()
        mat_code = entries['code'].get().strip()
        unit = entries['unit'].get().strip()
        out_qty = entries['quantity'].get().strip()
        receiver = entries['person'].get().strip()

        required_fields = {
            '出库日期': out_date,
            '物料编码': mat_code,
            '物料名称': mat_name,
            '出库数量': out_qty
        }

        missing_fields = [name for name, value in required_fields.items() if not value]
        if missing_fields:
            messagebox.showwarning("警告", f"请填写以下必填字段：{', '.join(missing_fields)}")
            return False, None

        try:
            out_qty = float(out_qty) if out_qty else 0

            sheet_name = self.get_sheet_name(sheet_type)
            existing_row = main_app.get_material_row(sheet_name, mat_name)

            if not existing_row:
                messagebox.showwarning("警告", f"物料 {mat_name} 不存在于总台账中，请先添加入库！")
                return False, None

            # 准备出库清单数据
            inventory_data = {
                '出库日期': out_date,
                '物料编码': mat_code,
                '物料名称': mat_name,
                '出库数量': out_qty,
                '单位': unit,
                '领用人': receiver
            }

            new_serial = main_app.add_to_queue('出库清单', inventory_data)

            # 准备总台账更新数据
            ledger_data = {
                '物料名称': mat_name,
                '出库数量': out_qty,
            }

            main_app.add_to_queue(sheet_name, ledger_data)

            # 调试信息
            print(f"已添加出库数据到缓存: {mat_name}, 序号: {new_serial}")

            return True, new_serial

        except Exception as e:
            messagebox.showerror("错误", f"保存失败：{str(e)}")
            return False, None