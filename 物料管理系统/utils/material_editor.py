import tkinter as tk
from tkinter import ttk, messagebox
import pandas as pd

class MaterialEditor:
    def __init__(self, main_app):
        self.main_app = main_app
        self.root = main_app.root

    def edit_material(self, material_name, material_code=None, source_sheet=None):
        """打开物料信息修改窗口"""
        if not self.main_app.check_file_exists():
            return

        # 获取物料当前信息
        material_info, source = self._get_material_info(material_name, material_code)

        if material_info is None:
            messagebox.showerror("错误", "未找到该物料信息！")
            return

        # 创建修改窗口
        edit_window = tk.Toplevel(self.root)
        edit_window.title(f"修改物料信息 - {material_name}")
        edit_window.geometry("600x700")
        edit_window.resizable(False, False)

        # 设置窗口模态
        edit_window.transient(self.root)
        edit_window.grab_set()

        # 主框架
        main_frame = ttk.Frame(edit_window, padding="20")
        main_frame.pack(fill=tk.BOTH, expand=True)

        # 标题
        ttk.Label(main_frame, text="物料信息修改", font=('微软雅黑', 16, 'bold')).pack(pady=(0, 20))

        # 提示信息
        ttk.Label(main_frame, text=f"数据来源：{source}", font=('微软雅黑', 9, 'italic')).pack(anchor=tk.W)

        # 创建编辑表单
        self._create_edit_form(main_frame, material_info, source, edit_window)

    def _get_material_info(self, material_name, material_code=None):
        """获取物料信息"""
        try:
            # 检查两个台账
            sheets_to_check = ['仓库总台账', '低值易耗总台账']
            source_names = ['仓库材料', '低值易耗']

            for sheet_name, source_name in zip(sheets_to_check, source_names):
                df = pd.read_excel(self.main_app.excel_file, sheet_name=sheet_name, header=3)

                # 根据名称或编码查找
                if material_name and '物料名称' in df.columns:
                    mask = df['物料名称'] == material_name
                elif material_code and '物料编码' in df.columns:
                    mask = df['物料编码'].astype(str) == str(material_code)
                else:
                    continue

                material_info = df[mask]

                if not material_info.empty:
                    # 返回第一条匹配的记录和来源
                    return material_info.iloc[0].to_dict(), source_name

            return None, None

        except Exception as e:
            messagebox.showerror("错误", f"获取物料信息失败：{str(e)}")
            return None, None

    def _create_edit_form(self, parent, material_info, source, edit_window):
        """创建编辑表单"""
        # 创建Canvas和Scrollbar实现滚动
        canvas = tk.Canvas(parent, borderwidth=0, highlightthickness=0)
        scrollbar = ttk.Scrollbar(parent, orient="vertical", command=canvas.yview)
        scrollable_frame = ttk.Frame(canvas)

        scrollable_frame.bind(
            "<Configure>",
            lambda e: canvas.configure(scrollregion=canvas.bbox("all"))
        )

        canvas.create_window((0, 0), window=scrollable_frame, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)

        # 定义字段分组
        field_groups = [
            {
                "title": "基本信息",
                "fields": [
                    ("物料编码", "物料编码", True),
                    ("物料名称", "物料名称", True),
                    ("物料类型", "物料类型", False),
                    ("物料型号", "物料型号", False),
                    ("单位", "单位", False),
                ]
            },
            {
                "title": "库存信息",
                "fields": [
                    ("仓位", "仓位", False),
                    ("初期总数量", "初期总数量", False),
                    ("入库数量", "入库数量", False),
                    ("出库数量", "出库数量", False),
                ]
            },
            {
                "title": "价格信息",
                "fields": [
                    ("单价", "单价", False),
                    ("总价", "总价", False),
                ]
            },
            {
                "title": "预警设置",
                "fields": [
                    ("预警数量", "预警数量", False),
                    ("极限库存", "极限库存", False),
                ]
            },
            {
                "title": "其他信息",
                "fields": [
                    ("备注", "备注", False),
                ]
            }
        ]

        # 存储所有输入框的变量
        self.entry_vars = {}

        # 创建各个分组
        for group in field_groups:
            self._create_field_group(scrollable_frame, group, material_info)

        # 按钮框架
        btn_frame = ttk.Frame(scrollable_frame)
        btn_frame.pack(fill=tk.X, pady=20)

        def save_changes():
            """保存修改"""
            self._save_material_changes(material_info, source, edit_window)

        def cancel_edit():
            """取消修改"""
            if messagebox.askyesno("确认", "确定要取消修改吗？"):
                edit_window.destroy()

        ttk.Button(btn_frame, text="保存修改", command=save_changes, width=15).pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame, text="取消", command=cancel_edit, width=15).pack(side=tk.LEFT, padx=5)

        # 放置Canvas和Scrollbar
        canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

        # 绑定鼠标滚轮
        def _on_mousewheel(event):
            canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")

        canvas.bind_all("<MouseWheel>", _on_mousewheel)

        # 窗口关闭时解绑鼠标滚轮
        def on_closing():
            canvas.unbind_all("<MouseWheel>")
            edit_window.destroy()

        edit_window.protocol("WM_DELETE_WINDOW", on_closing)

    def _create_field_group(self, parent, group, material_info):
        """创建字段分组"""
        # 分组框架
        group_frame = ttk.LabelFrame(parent, text=group["title"], padding="10")
        group_frame.pack(fill=tk.X, pady=(0, 10))

        for i, (label_text, field_name, required) in enumerate(group["fields"]):
            frame = ttk.Frame(group_frame)
            frame.pack(fill=tk.X, pady=2)

            # 标签
            label = ttk.Label(frame, text=f"{label_text}：", width=12, anchor=tk.E)
            label.pack(side=tk.LEFT, padx=(0, 10))

            # 获取原始值
            original_value = material_info.get(field_name, "")
            if pd.isna(original_value):
                original_value = ""

            # 如果是数字类型，格式化显示
            if isinstance(original_value, (int, float)):
                if field_name in ["单价", "总价"]:
                    display_value = f"{original_value:.2f}"
                else:
                    display_value = f"{original_value:.0f}"
            else:
                display_value = str(original_value)

            # 创建变量
            var = tk.StringVar(value=display_value)
            self.entry_vars[field_name] = var

            # 创建输入框
            if field_name == "备注":
                entry = ttk.Entry(frame, textvariable=var, width=40)
            else:
                entry = ttk.Entry(frame, textvariable=var, width=30)

            entry.pack(side=tk.LEFT, fill=tk.X, expand=True)

            # 如果字段是只读的
            if field_name in ["物料编码", "物料名称"]:
                entry.config(state='readonly')
                ttk.Label(frame, text="(不可修改)", foreground='gray').pack(side=tk.LEFT, padx=5)

            # 显示原始值
            if field_name not in ["物料编码", "物料名称"]:
                ttk.Label(frame, text=f"原值: {display_value}", foreground='gray',
                          font=('微软雅黑', 8)).pack(side=tk.LEFT, padx=10)

    def _save_material_changes(self, original_info, source, edit_window):
        """保存物料信息修改"""
        try:
            # 收集修改后的值
            updated_info = original_info.copy()
            changes_made = False
            changes_log = []

            for field_name, var in self.entry_vars.items():
                new_value = var.get().strip()
                old_value = original_info.get(field_name, "")

                # 处理空值
                if new_value == "":
                    new_value = None

                # 类型转换
                if field_name in ["单价", "总价"] and new_value is not None:
                    try:
                        new_value = float(new_value)
                    except ValueError:
                        messagebox.showerror("错误", f"{field_name}必须为数字！")
                        return
                elif field_name in ["初期总数量", "入库数量", "出库数量", "预警数量", "极限库存"] and new_value is not None:
                    try:
                        new_value = int(float(new_value))
                    except ValueError:
                        messagebox.showerror("错误", f"{field_name}必须为整数！")
                        return

                # 检查是否有修改
                if pd.isna(old_value) and new_value is None:
                    continue
                elif not pd.isna(old_value) and new_value is None:
                    changes_made = True
                    changes_log.append(f"{field_name}: {old_value} -> 空")
                elif new_value != old_value:
                    changes_made = True
                    changes_log.append(f"{field_name}: {old_value} -> {new_value}")

                updated_info[field_name] = new_value

            if not changes_made:
                messagebox.showinfo("提示", "没有检测到任何修改！")
                return

            # 确认修改
            if not messagebox.askyesno("确认修改", f"确定要保存以下修改吗？\n\n" + "\n".join(changes_log[:10])):
                return

            # 读取原始Excel文件
            excel_file = self.main_app.excel_file

            # 确定要修改的sheet
            if source == "仓库材料":
                sheet_name = '仓库总台账'
            else:
                sheet_name = '低值易耗总台账'

            # 读取sheet
            df = pd.read_excel(excel_file, sheet_name=sheet_name, header=3)

            # 找到要修改的行
            mask = None
            if '物料编码' in df.columns and '物料编码' in original_info:
                mask = df['物料编码'].astype(str) == str(original_info['物料编码'])
            elif '物料名称' in df.columns and '物料名称' in original_info:
                mask = df['物料名称'] == original_info['物料名称']

            if mask is None or not mask.any():
                messagebox.showerror("错误", "在Excel文件中找不到该物料！")
                return

            # 更新数据
            for field_name, new_value in updated_info.items():
                if field_name in df.columns:
                    df.loc[mask, field_name] = new_value

            # 保存回Excel
            with pd.ExcelWriter(excel_file, engine='openpyxl', mode='a', if_sheet_exists='replace') as writer:
                df.to_excel(writer, sheet_name=sheet_name, index=False, header=True, startrow=3)

            messagebox.showinfo("成功", "物料信息修改成功！")
            edit_window.destroy()

            # 刷新显示（如果详情窗口还在）
            self._refresh_detail_window(original_info['物料名称'])

        except Exception as e:
            messagebox.showerror("错误", f"保存修改失败：{str(e)}")

    def _refresh_detail_window(self, material_name):
        """刷新物料详情窗口"""
        try:
            # 查找并刷新已有的详情窗口
            for widget in self.root.winfo_children():
                if isinstance(widget, tk.Toplevel) and material_name in widget.title():
                    widget.destroy()
                    # 重新打开详情窗口
                    from query_module import QueryModule
                    query_module = QueryModule(self.main_app)
                    query_module.show_material_details(material_name)
                    break
        except:
            pass