import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import pandas as pd
from datetime import datetime
from utils.material_editor import MaterialEditor
import threading


class QueryModule:
    def __init__(self, main_app):
        self.main_app = main_app
        self.root = main_app.root
        self.query_cache = {}  # 查询结果缓存
        self.search_history = []  # 搜索历史

    def show_query_interface(self, query_type):
        """显示查询界面"""
        if not self.main_app.check_file_exists():
            return

        # 清空右侧框架
        for widget in self.main_app.right_frame.winfo_children():
            widget.destroy()

        if query_type == 'name':
            self.create_name_query_interface(self.main_app.right_frame)
        elif query_type == 'code':
            self.create_code_query_interface(self.main_app.right_frame)  # 这个方法名保持不变

    def _get_cached_dataframe(self, sheet_name):
        """从缓存获取DataFrame"""
        cache_key = f"df_{sheet_name}"

        # 检查缓存是否存在且有效
        if cache_key in self.query_cache:
            cached_df, timestamp = self.query_cache[cache_key]
            # 缓存5分钟内有效
            if (datetime.now() - timestamp).seconds < 300:
                return cached_df.copy()

        # 重新加载并缓存
        try:
            df = pd.read_excel(self.main_app.excel_file, sheet_name=sheet_name,
                               header=3 if '台账' in sheet_name else 0,
                               dtype={'物料编码': str, '物料类型': str})
            self.query_cache[cache_key] = (df, datetime.now())
            return df.copy()
        except Exception as e:
            print(f"加载工作表 {sheet_name} 失败：{e}")
            return None

    def _clear_cache(self):
        """清理过期缓存"""
        now = datetime.now()
        expired_keys = []
        for key, (_, timestamp) in self.query_cache.items():
            if (now - timestamp).seconds > 300:  # 超过5分钟
                expired_keys.append(key)

        for key in expired_keys:
            del self.query_cache[key]

    def create_name_query_interface(self, parent):
        """创建按名称查询界面"""
        main_frame = ttk.Frame(parent, padding="20")
        main_frame.pack(fill=tk.BOTH, expand=True)

        ttk.Label(main_frame, text="物料名称查询", font=('微软雅黑', 14, 'bold')).pack(pady=10)

        # 查询条件框架
        query_frame = ttk.LabelFrame(main_frame, text="查询条件", padding="15")
        query_frame.pack(fill=tk.X, pady=10)

        # 输入行
        input_frame = ttk.Frame(query_frame)
        input_frame.pack(fill=tk.X, pady=5)

        ttk.Label(input_frame, text="请输入物料名称：").pack(side=tk.LEFT)
        name_entry = ttk.Entry(input_frame, width=30)
        name_entry.pack(side=tk.LEFT, padx=5)

        # 智能提示下拉框（基于搜索历史）
        if self.search_history:
            history_combo = ttk.Combobox(input_frame, values=self.search_history[-10:],
                                         width=15, state='readonly')
            history_combo.pack(side=tk.LEFT, padx=5)
            history_combo.bind('<<ComboboxSelected>>',
                               lambda e: name_entry.delete(0, tk.END) or
                                         name_entry.insert(0, history_combo.get()))

        # 查询范围
        range_frame = ttk.Frame(query_frame)
        range_frame.pack(fill=tk.X, pady=5)

        ttk.Label(range_frame, text="查询范围：").pack(side=tk.LEFT)

        range_var = tk.StringVar(value="all")
        ttk.Radiobutton(range_frame, text="所有台账", variable=range_var, value="all").pack(side=tk.LEFT, padx=5)
        ttk.Radiobutton(range_frame, text="仓库材料", variable=range_var, value="warehouse").pack(side=tk.LEFT, padx=5)
        ttk.Radiobutton(range_frame, text="低值易耗", variable=range_var, value="consumable").pack(side=tk.LEFT, padx=5)

        # 高级选项
        advanced_frame = ttk.Frame(query_frame)
        advanced_frame.pack(fill=tk.X, pady=5)

        exact_match_var = tk.BooleanVar(value=False)
        case_sensitive_var = tk.BooleanVar(value=False)

        ttk.Checkbutton(advanced_frame, text="精确匹配", variable=exact_match_var).pack(side=tk.LEFT, padx=5)
        ttk.Checkbutton(advanced_frame, text="区分大小写", variable=case_sensitive_var).pack(side=tk.LEFT, padx=5)

        # 按钮框架
        btn_frame = ttk.Frame(main_frame)
        btn_frame.pack(fill=tk.X, pady=20)

        # 结果显示区域
        result_frame = ttk.LabelFrame(main_frame, text="查询结果", padding="10")
        result_frame.pack(fill=tk.BOTH, expand=True, pady=10)

        # 创建结果显示树形表格
        columns = ('物料名称', '物料编码', '剩余总数量', '仓位', '数据来源')
        result_tree = ttk.Treeview(result_frame, columns=columns, show='headings', height=8)

        # 设置列标题和宽度
        column_widths = {
            '物料名称': 150,
            '物料编码': 120,
            '剩余总数量': 100,
            '仓位': 100,
            '数据来源': 100
        }

        for col in columns:
            result_tree.heading(col, text=col)
            result_tree.column(col, width=column_widths.get(col, 100), anchor='center')

        # 添加滚动条
        vsb = ttk.Scrollbar(result_frame, orient="vertical", command=result_tree.yview)
        hsb = ttk.Scrollbar(result_frame, orient="horizontal", command=result_tree.xview)
        result_tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)

        result_tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        hsb.grid(row=1, column=0, sticky="ew")

        result_frame.grid_rowconfigure(0, weight=1)
        result_frame.grid_columnconfigure(0, weight=1)

        # 状态栏
        status_label = ttk.Label(main_frame, text="", font=('微软雅黑', 9))
        status_label.pack(fill=tk.X, pady=5)

        def do_query():
            """执行查询（使用缓存）"""
            keyword = name_entry.get().strip()
            if not keyword:
                messagebox.showwarning("警告", "请输入物料名称！")
                return

            # 添加到搜索历史
            if keyword not in self.search_history:
                self.search_history.append(keyword)
                if len(self.search_history) > 20:
                    self.search_history.pop(0)

            # 清空结果
            for item in result_tree.get_children():
                result_tree.delete(item)

            status_label.config(text="正在查询中...")
            self.root.update()

            # 在新线程中执行查询，避免界面卡顿
            def query_thread():
                try:
                    query_scope = range_var.get()
                    exact_match = exact_match_var.get()
                    case_sensitive = case_sensitive_var.get()

                    if query_scope == 'warehouse':
                        sheets_to_read = ['仓库总台账']
                    elif query_scope == 'consumable':
                        sheets_to_read = ['低值易耗总台账']
                    else:
                        sheets_to_read = ['仓库总台账', '低值易耗总台账']

                    record_count = 0

                    for sheet_name in sheets_to_read:
                        # 从缓存获取DataFrame
                        df = self._get_cached_dataframe(sheet_name)
                        if df is None:
                            continue

                        if '物料名称' in df.columns:
                            # 执行查询
                            if exact_match:
                                if case_sensitive:
                                    mask = df['物料名称'] == keyword
                                else:
                                    mask = df['物料名称'].str.lower() == keyword.lower()
                            else:
                                if case_sensitive:
                                    mask = df['物料名称'].str.contains(keyword, na=False)
                                else:
                                    mask = df['物料名称'].str.contains(keyword, na=False, case=False)

                            query_result = df[mask]

                            for _, row in query_result.iterrows():
                                remaining = row.get('剩余总数量', 0)
                                if pd.notna(remaining):
                                    try:
                                        remaining = float(remaining)
                                    except:
                                        remaining = 0

                                self.root.after(0, lambda r=row, s=sheet_name: result_tree.insert('', 'end', values=(
                                    r.get('物料名称', ''),
                                    r.get('物料编码', ''),
                                    f"{remaining:,.0f}" if isinstance(remaining, (int, float)) else remaining,
                                    r.get('仓位', ''),
                                    '仓库' if '仓库' in s else '低值易耗'
                                )))

                            record_count += len(query_result)

                    self.root.after(0, lambda: status_label.config(
                        text=f"查询完成，找到 {record_count} 条记录 (来自缓存)"))

                    if record_count == 0:
                        self.root.after(0, lambda: messagebox.showinfo("提示", "未找到匹配的物料！"))

                except Exception as e:
                    self.root.after(0, lambda: messagebox.showerror("错误", f"查询失败：{str(e)}"))
                finally:
                    self.root.after(0, lambda: status_label.config(text="就绪"))

            # 启动查询线程
            threading.Thread(target=query_thread, daemon=True).start()

        def view_details():
            """查看物料详细信息"""
            selected = result_tree.selection()
            if not selected:
                messagebox.showwarning("警告", "请先选择一条记录！")
                return

            item = result_tree.item(selected[0])
            material_name = item['values'][0]
            source = item['values'][4]  # 数据来源
            self.show_material_details(material_name, source)

        ttk.Button(btn_frame, text="查询", command=do_query, width=12).pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame, text="查看详情", command=view_details, width=12).pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame, text="刷新缓存",
                   command=lambda: [self._clear_cache(), messagebox.showinfo("成功", "缓存已刷新")],
                   width=12).pack(side=tk.LEFT, padx=5)

        name_entry.bind('<Return>', lambda e: do_query())

    def create_code_query_interface(self, parent):
        """创建按编码查询界面"""
        main_frame = ttk.Frame(parent, padding="20")
        main_frame.pack(fill=tk.BOTH, expand=True)

        ttk.Label(main_frame, text="物料编码查询", font=('微软雅黑', 14, 'bold')).pack(pady=10)

        # 查询条件框架
        query_frame = ttk.LabelFrame(main_frame, text="查询条件", padding="15")
        query_frame.pack(fill=tk.X, pady=10)

        # 输入行
        input_frame = ttk.Frame(query_frame)
        input_frame.pack(fill=tk.X, pady=5)

        ttk.Label(input_frame, text="请输入物料编码：").pack(side=tk.LEFT)
        code_entry = ttk.Entry(input_frame, width=30)
        code_entry.pack(side=tk.LEFT, padx=5)

        # 查询范围
        range_frame = ttk.Frame(query_frame)
        range_frame.pack(fill=tk.X, pady=5)

        ttk.Label(range_frame, text="查询范围：").pack(side=tk.LEFT)

        range_var = tk.StringVar(value="all")
        ttk.Radiobutton(range_frame, text="所有台账", variable=range_var, value="all").pack(side=tk.LEFT, padx=5)
        ttk.Radiobutton(range_frame, text="仓库材料", variable=range_var, value="warehouse").pack(side=tk.LEFT, padx=5)
        ttk.Radiobutton(range_frame, text="低值易耗", variable=range_var, value="consumable").pack(side=tk.LEFT, padx=5)

        # 高级选项
        advanced_frame = ttk.Frame(query_frame)
        advanced_frame.pack(fill=tk.X, pady=5)

        exact_match_var = tk.BooleanVar(value=False)
        case_sensitive_var = tk.BooleanVar(value=False)

        ttk.Checkbutton(advanced_frame, text="精确匹配", variable=exact_match_var).pack(side=tk.LEFT, padx=5)
        ttk.Checkbutton(advanced_frame, text="区分大小写", variable=case_sensitive_var).pack(side=tk.LEFT, padx=5)

        # 按钮框架
        btn_frame = ttk.Frame(main_frame)
        btn_frame.pack(fill=tk.X, pady=20)

        # 结果显示区域
        result_frame = ttk.LabelFrame(main_frame, text="查询结果", padding="10")
        result_frame.pack(fill=tk.BOTH, expand=True, pady=10)

        # 创建结果显示树形表格
        columns = ('物料编码', '物料名称', '剩余总数量', '仓位', '数据来源')
        result_tree = ttk.Treeview(result_frame, columns=columns, show='headings', height=8)

        # 设置列标题和宽度
        column_widths = {
            '物料编码': 150,
            '物料名称': 150,
            '剩余总数量': 100,
            '仓位': 100,
            '数据来源': 100
        }

        for col in columns:
            result_tree.heading(col, text=col)
            result_tree.column(col, width=column_widths.get(col, 100), anchor='center')

        # 添加滚动条
        vsb = ttk.Scrollbar(result_frame, orient="vertical", command=result_tree.yview)
        hsb = ttk.Scrollbar(result_frame, orient="horizontal", command=result_tree.xview)
        result_tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)

        result_tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        hsb.grid(row=1, column=0, sticky="ew")

        result_frame.grid_rowconfigure(0, weight=1)
        result_frame.grid_columnconfigure(0, weight=1)

        # 状态栏
        status_label = ttk.Label(main_frame, text="", font=('微软雅黑', 9))
        status_label.pack(fill=tk.X, pady=5)

        def do_query():
            """执行查询（使用缓存）"""
            keyword = code_entry.get().strip()
            if not keyword:
                messagebox.showwarning("警告", "请输入物料编码！")
                return

            # 清空结果
            for item in result_tree.get_children():
                result_tree.delete(item)

            status_label.config(text="正在查询中...")
            self.root.update()

            # 在新线程中执行查询
            def query_thread():
                try:
                    query_scope = range_var.get()
                    exact_match = exact_match_var.get()
                    case_sensitive = case_sensitive_var.get()

                    if query_scope == 'warehouse':
                        sheets_to_read = ['仓库总台账']
                    elif query_scope == 'consumable':
                        sheets_to_read = ['低值易耗总台账']
                    else:
                        sheets_to_read = ['仓库总台账', '低值易耗总台账']

                    record_count = 0

                    for sheet_name in sheets_to_read:
                        # 从缓存获取DataFrame
                        df = self._get_cached_dataframe(sheet_name)
                        if df is None:
                            continue

                        if '物料编码' in df.columns:
                            # 执行查询
                            df['物料编码'] = df['物料编码'].astype(str)

                            if exact_match:
                                if case_sensitive:
                                    mask = df['物料编码'] == keyword
                                else:
                                    mask = df['物料编码'].str.lower() == keyword.lower()
                            else:
                                if case_sensitive:
                                    mask = df['物料编码'].str.contains(keyword, na=False)
                                else:
                                    mask = df['物料编码'].str.contains(keyword, na=False, case=False)

                            query_result = df[mask]

                            for _, row in query_result.iterrows():
                                remaining = row.get('剩余总数量', 0)
                                if pd.notna(remaining):
                                    try:
                                        remaining = float(remaining)
                                    except:
                                        remaining = 0

                                self.root.after(0, lambda r=row, s=sheet_name: result_tree.insert('', 'end', values=(
                                    r.get('物料编码', ''),
                                    r.get('物料名称', ''),
                                    f"{remaining:,.0f}" if isinstance(remaining, (int, float)) else remaining,
                                    r.get('仓位', ''),
                                    '仓库' if '仓库' in s else '低值易耗'
                                )))

                            record_count += len(query_result)

                    self.root.after(0, lambda: status_label.config(
                        text=f"查询完成，找到 {record_count} 条记录 (来自缓存)"))

                    if record_count == 0:
                        self.root.after(0, lambda: messagebox.showinfo("提示", "未找到匹配的物料！"))

                except Exception as e:
                    self.root.after(0, lambda: messagebox.showerror("错误", f"查询失败：{str(e)}"))
                finally:
                    self.root.after(0, lambda: status_label.config(text="就绪"))

            # 启动查询线程
            threading.Thread(target=query_thread, daemon=True).start()

        def view_details():
            """查看物料详细信息"""
            selected = result_tree.selection()
            if not selected:
                messagebox.showwarning("警告", "请先选择一条记录！")
                return

            item = result_tree.item(selected[0])
            material_name = item['values'][1]  # 第二列是物料名称
            source = item['values'][4]  # 数据来源
            self.show_material_details(material_name, source)

        ttk.Button(btn_frame, text="查询", command=do_query, width=12).pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame, text="查看详情", command=view_details, width=12).pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame, text="刷新缓存",
                   command=lambda: [self._clear_cache(), messagebox.showinfo("成功", "缓存已刷新")],
                   width=12).pack(side=tk.LEFT, padx=5)

        code_entry.bind('<Return>', lambda e: do_query())

    def show_material_details(self, material_name, source=None):
        """显示物料详细信息"""
        if not self.main_app.check_file_exists():
            return

        detail_window = tk.Toplevel(self.root)
        detail_window.title(f"物料详情 - {material_name}")
        detail_window.geometry("850x700")
        detail_window.transient(self.root)

        # 添加按钮框架
        button_frame = ttk.Frame(detail_window)
        button_frame.pack(fill=tk.X, padx=10, pady=(10, 0))

        # 添加修改按钮
        editor = MaterialEditor(self.main_app)

        def edit_material():
            # 从缓存获取物料编码
            material_code = None
            source_type = None
            try:
                if source == '仓库' or source is None:
                    df = self._get_cached_dataframe('仓库总台账')
                    if df is not None:
                        info = df[df['物料名称'] == material_name]
                        if not info.empty:
                            material_code = info.iloc[0].get('物料编码')
                            source_type = "仓库材料"

                if (source == '低值易耗' or source is None) and material_code is None:
                    df = self._get_cached_dataframe('低值易耗总台账')
                    if df is not None:
                        info = df[df['物料名称'] == material_name]
                        if not info.empty:
                            material_code = info.iloc[0].get('物料编码')
                            source_type = "低值易耗"

                if material_code and source_type:
                    editor.edit_material(material_name, material_code, source_type)
                else:
                    messagebox.showerror("错误", "未找到该物料信息！")

            except Exception as e:
                messagebox.showerror("错误", f"准备修改失败：{str(e)}")

        ttk.Button(button_frame, text="✏️ 修改信息", command=edit_material,
                   width=15).pack(side=tk.RIGHT, padx=5)

        # 创建标签页
        notebook = ttk.Notebook(detail_window)
        notebook.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)

        info_frame = ttk.Frame(notebook)
        notebook.add(info_frame, text="基本信息")

        in_frame = ttk.Frame(notebook)
        notebook.add(in_frame, text="入库记录")

        out_frame = ttk.Frame(notebook)
        notebook.add(out_frame, text="出库记录")

        # 异步加载数据
        status_label = ttk.Label(detail_window, text="正在加载数据...", font=('微软雅黑', 9))
        status_label.pack(pady=5)

        def load_data():
            try:
                self.show_material_basic_info(info_frame, material_name, source)
                self.show_material_transactions(in_frame, material_name, '入库清单')
                self.show_material_transactions(out_frame, material_name, '出库清单')
                status_label.config(text="")
            except Exception as e:
                status_label.config(text=f"加载失败：{str(e)}")

        threading.Thread(target=load_data, daemon=True).start()

    def show_material_basic_info(self, parent, material_name, source=None):
        """显示物料基本信息（使用缓存）"""
        info_frame = ttk.LabelFrame(parent, text="物料档案", padding="20")
        info_frame.pack(fill=tk.BOTH, expand=True, padx=20, pady=20)

        try:
            info = None
            stock_source = ""

            if source == '仓库' or source is None:
                df = self._get_cached_dataframe('仓库总台账')
                if df is not None:
                    warehouse_info = df[df['物料名称'] == material_name]
                    if not warehouse_info.empty:
                        info = warehouse_info.iloc[0]
                        stock_source = "仓库"

            if (source == '低值易耗' or source is None) and info is None:
                df = self._get_cached_dataframe('低值易耗总台账')
                if df is not None:
                    consumable_info = df[df['物料名称'] == material_name]
                    if not consumable_info.empty:
                        info = consumable_info.iloc[0]
                        stock_source = "低值易耗"

            if info is None:
                ttk.Label(info_frame, text="未找到该物料的基本信息！",
                          font=('微软雅黑', 12)).pack(pady=20)
                return

            # 创建左右两列显示
            main_container = ttk.Frame(info_frame)
            main_container.pack(fill=tk.BOTH, expand=True)

            # 基本字段定义
            basic_fields = [
                ("物料编码", "物料编码", True),
                ("物料名称", "物料名称", True),
                ("物料类型", "物料类型", False),
                ("物料型号", "物料型号", False),
                ("单位", "单位", False),
                ("仓位", "仓位", False),
            ]

            # 数量字段
            quantity_fields = [
                ("初期总数量", "初期总数量", True),
                ("入库数量", "入库数量", True),
                ("出库数量", "出库数量", True),
                ("单价", "单价", True),
                ("预警数量", "预警数量", False),
                ("极限库存", "极限库存", False),
            ]

            # 左侧：基本信息
            left_frame = ttk.LabelFrame(main_container, text="基本信息", padding="10")
            left_frame.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(0, 5))

            for label, field, is_important in basic_fields:
                frame = ttk.Frame(left_frame)
                frame.pack(fill=tk.X, pady=3)

                font = ('微软雅黑', 10, 'bold') if is_important else ('微软雅黑', 10)
                ttk.Label(frame, text=f"{label}：", font=font, width=10).pack(side=tk.LEFT)

                value = info.get(field, '')
                if pd.isna(value):
                    value = ''

                ttk.Label(frame, text=str(value), font=('微软雅黑', 10)).pack(side=tk.LEFT, padx=5)

            # 右侧：数量信息
            right_frame = ttk.LabelFrame(main_container, text="数量信息", padding="10")
            right_frame.pack(side=tk.RIGHT, fill=tk.BOTH, expand=True, padx=(5, 0))

            for label, field, is_important in quantity_fields:
                frame = ttk.Frame(right_frame)
                frame.pack(fill=tk.X, pady=3)

                font = ('微软雅黑', 10, 'bold') if is_important else ('微软雅黑', 10)
                ttk.Label(frame, text=f"{label}：", font=font, width=10).pack(side=tk.LEFT)

                value = info.get(field, 0)
                if pd.isna(value):
                    value = 0

                if field in ["单价"]:
                    display_value = f"¥ {float(value):,.2f}" if value else "¥ 0.00"
                else:
                    try:
                        display_value = f"{float(value):,.0f}"
                    except:
                        display_value = str(value)

                ttk.Label(frame, text=display_value, font=('微软雅黑', 10)).pack(side=tk.LEFT, padx=5)

            # 备注
            remark = info.get('备注', '')
            if pd.notna(remark) and remark:
                remark_frame = ttk.LabelFrame(info_frame, text="备注", padding="10")
                remark_frame.pack(fill=tk.X, pady=10)
                ttk.Label(remark_frame, text=str(remark), wraplength=600).pack()

            # 来源和库存汇总
            bottom_frame = ttk.Frame(info_frame)
            bottom_frame.pack(fill=tk.X, pady=10)

            ttk.Label(bottom_frame, text=f"数据来源：{stock_source}",
                      font=('微软雅黑', 9, 'italic')).pack(side=tk.LEFT)

            # 计算剩余数量
            try:
                initial = float(info.get('初期总数量', 0) or 0)
                inbound = float(info.get('入库数量', 0) or 0)
                outbound = float(info.get('出库数量', 0) or 0)
                remaining = initial + inbound - outbound
                unit = info.get('单位', '')

                remaining_text = f"当前库存：{remaining:,.0f} {unit}"
                color = 'red' if remaining < float(info.get('预警数量', 0) or 0) else 'black'

                ttk.Label(bottom_frame, text=remaining_text,
                          font=('微软雅黑', 11, 'bold'), foreground=color).pack(side=tk.RIGHT)
            except:
                pass

        except Exception as e:
            ttk.Label(info_frame, text=f"加载信息失败：{str(e)}",
                      font=('微软雅黑', 12)).pack(pady=20)

    def show_material_transactions(self, parent, material_name, sheet_name):
        """显示物料的出入库记录（使用缓存）"""
        frame = ttk.Frame(parent)
        frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)

        try:
            # 从缓存获取数据
            df = self._get_cached_dataframe(sheet_name)
            if df is None:
                ttk.Label(frame, text="无法加载数据").pack(pady=50)
                return

            material_df = df[df['物料名称'] == material_name]

            if material_df.empty:
                ttk.Label(frame, text=f"没有找到该物料的{sheet_name}记录").pack(pady=50)
                return

            # 创建表格
            columns = list(material_df.columns)
            tree = ttk.Treeview(frame, columns=columns, show='headings', height=12)

            for col in columns:
                tree.heading(col, text=col)
                # 智能调整列宽
                max_width = max(len(str(col)) * 10, 80)
                for val in material_df[col].head(5):
                    if pd.notna(val):
                        max_width = max(max_width, len(str(val)) * 10)
                tree.column(col, width=min(max_width, 150), anchor='center')

            # 滚动条
            vsb = ttk.Scrollbar(frame, orient="vertical", command=tree.yview)
            hsb = ttk.Scrollbar(frame, orient="horizontal", command=tree.xview)
            tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)

            tree.grid(row=0, column=0, sticky="nsew")
            vsb.grid(row=0, column=1, sticky="ns")
            hsb.grid(row=1, column=0, sticky="ew")

            frame.grid_rowconfigure(0, weight=1)
            frame.grid_columnconfigure(0, weight=1)

            # 插入数据
            for _, row in material_df.iterrows():
                values = []
                for col in columns:
                    val = row[col]
                    if pd.isna(val):
                        values.append("")
                    elif isinstance(val, (int, float)):
                        if col in ['单价', '总价']:
                            values.append(f"¥ {val:,.2f}")
                        else:
                            values.append(f"{val:,.0f}")
                    else:
                        values.append(str(val))
                tree.insert("", "end", values=values)

            # 添加统计信息
            stats_frame = ttk.Frame(frame)
            stats_frame.grid(row=2, column=0, pady=5, sticky="ew")

            if sheet_name == '入库清单' and '入库数量' in material_df.columns:
                total_in = material_df['入库数量'].sum()
                ttk.Label(stats_frame,
                          text=f"累计入库数量：{total_in:,.0f}",
                          font=('微软雅黑', 10, 'bold')).pack(side=tk.LEFT, padx=10)

            elif sheet_name == '出库清单' and '出库数量' in material_df.columns:
                total_out = material_df['出库数量'].sum()
                ttk.Label(stats_frame,
                          text=f"累计出库数量：{total_out:,.0f}",
                          font=('微软雅黑', 10, 'bold')).pack(side=tk.LEFT, padx=10)

            # 添加记录数显示
            ttk.Label(stats_frame,
                      text=f"共 {len(material_df)} 条记录",
                      font=('微软雅黑', 10)).pack(side=tk.RIGHT, padx=10)

        except Exception as e:
            ttk.Label(frame, text=f"加载记录失败：{str(e)}").pack(pady=50)

    def show_stock_warning(self):
        """显示库存预警"""
        if not self.main_app.check_file_exists():
            return

        for widget in self.main_app.right_frame.winfo_children():
            widget.destroy()

        main_frame = ttk.Frame(self.main_app.right_frame, padding="20")
        main_frame.pack(fill=tk.BOTH, expand=True)

        ttk.Label(main_frame, text="库存预警", font=('微软雅黑', 16, 'bold')).pack(pady=10)

        # 刷新按钮
        refresh_btn = ttk.Button(main_frame, text="刷新预警",
                                 command=lambda: self.refresh_warning_display(notebook))
        refresh_btn.pack(anchor='e', pady=5)

        notebook = ttk.Notebook(main_frame)
        notebook.pack(fill=tk.BOTH, expand=True, pady=10)

        warehouse_frame = ttk.Frame(notebook)
        notebook.add(warehouse_frame, text="仓库材料")

        consumable_frame = ttk.Frame(notebook)
        notebook.add(consumable_frame, text="低值易耗")

        # 在新线程中加载预警数据
        status_label = ttk.Label(main_frame, text="正在加载预警数据...", font=('微软雅黑', 9))
        status_label.pack(pady=5)

        def load_warning_data():
            try:
                self.show_stock_warning_for_sheet(warehouse_frame, '仓库总台账')
                self.show_stock_warning_for_sheet(consumable_frame, '低值易耗总台账')
                status_label.config(text="")
            except Exception as e:
                status_label.config(text=f"加载失败：{str(e)}")

        threading.Thread(target=load_warning_data, daemon=True).start()

    def refresh_warning_display(self, notebook):
        """刷新预警显示"""
        # 清除缓存中相关数据
        cache_keys = [k for k in self.query_cache.keys()
                      if '仓库总台账' in k or '低值易耗总台账' in k]
        for key in cache_keys:
            del self.query_cache[key]

        # 重新加载
        warehouse_frame = notebook.winfo_children()[0]
        consumable_frame = notebook.winfo_children()[1]

        for frame in [warehouse_frame, consumable_frame]:
            for widget in frame.winfo_children():
                widget.destroy()

        self.show_stock_warning_for_sheet(warehouse_frame, '仓库总台账')
        self.show_stock_warning_for_sheet(consumable_frame, '低值易耗总台账')

        messagebox.showinfo("成功", "预警数据已刷新")

    def show_stock_warning_for_sheet(self, parent, sheet_name):
        """显示指定台账的库存预警（使用缓存）"""
        try:
            # 从缓存获取数据
            df = self._get_cached_dataframe(sheet_name)
            if df is None:
                ttk.Label(parent, text="无法加载数据").pack(pady=50)
                return

            required_columns = ['物料名称', '物料编码', '剩余总数量', '单位', '仓位']
            if not all(col in df.columns for col in required_columns):
                ttk.Label(parent, text="台账缺少必要字段").pack(pady=50)
                return

            if '预警数量' not in df.columns or '极限库存' not in df.columns:
                ttk.Label(parent, text="该台账没有设置预警数量和极限库存").pack(pady=50)
                return

            # 转换为数值类型
            for col in ['剩余总数量', '预警数量', '极限库存']:
                if col in df.columns:
                    df[col] = pd.to_numeric(df[col], errors='coerce').fillna(0)

            # 筛选预警物料
            warning_df = df[df['剩余总数量'] < df['预警数量']].copy()

            if warning_df.empty:
                ttk.Label(parent, text="当前没有库存预警的物料",
                          font=('微软雅黑', 12)).pack(pady=50)
                return

            # 创建主框架
            main_container = ttk.Frame(parent)
            main_container.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)

            # 创建表格
            columns = ['物料名称', '物料编码', '剩余总数量', '预警数量',
                       '极限库存', '单位', '仓位', '预警等级', '缺货数量']
            tree = ttk.Treeview(main_container, columns=columns, show='headings', height=15)

            column_widths = {
                '物料名称': 150,
                '物料编码': 120,
                '剩余总数量': 100,
                '预警数量': 100,
                '极限库存': 100,
                '单位': 80,
                '仓位': 100,
                '预警等级': 100,
                '缺货数量': 100
            }

            for col in columns:
                tree.heading(col, text=col)
                tree.column(col, width=column_widths.get(col, 100), anchor='center')

            # 滚动条
            vsb = ttk.Scrollbar(main_container, orient="vertical", command=tree.yview)
            hsb = ttk.Scrollbar(main_container, orient="horizontal", command=tree.xview)
            tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)

            tree.grid(row=0, column=0, sticky="nsew")
            vsb.grid(row=0, column=1, sticky="ns")
            hsb.grid(row=1, column=0, sticky="ew")

            main_container.grid_rowconfigure(0, weight=1)
            main_container.grid_columnconfigure(0, weight=1)

            # 统计信息
            stats = {'red': 0, 'yellow': 0, 'total': 0}

            # 插入数据
            for _, row in warning_df.iterrows():
                remaining = float(row['剩余总数量'])
                warning_qty = float(row.get('预警数量', 0))
                limit_qty = float(row.get('极限库存', 0))

                if remaining < limit_qty:
                    level = "红色预警"
                    tag = 'red'
                    stats['red'] += 1
                    shortage = limit_qty - remaining
                elif remaining < warning_qty:
                    level = "黄色预警"
                    tag = 'yellow'
                    stats['yellow'] += 1
                    shortage = warning_qty - remaining
                else:
                    level = "正常"
                    tag = 'normal'
                    shortage = 0

                stats['total'] += 1

                values = (
                    row.get('物料名称', ''),
                    row.get('物料编码', ''),
                    f"{remaining:,.0f}",
                    f"{warning_qty:,.0f}",
                    f"{limit_qty:,.0f}",
                    row.get('单位', ''),
                    row.get('仓位', ''),
                    level,
                    f"{shortage:,.0f}" if shortage > 0 else "-"
                )

                tree.insert('', 'end', values=values, tags=(tag,))

            # 设置颜色标签
            tree.tag_configure('red', background='#ffcccc')
            tree.tag_configure('yellow', background='#ffffcc')
            tree.tag_configure('normal', background='white')

            # 统计信息栏
            stats_frame = ttk.Frame(parent)
            stats_frame.pack(fill=tk.X, padx=10, pady=5)

            ttk.Label(stats_frame,
                      text=f"预警物料总数：{stats['total']} 种",
                      font=('微软雅黑', 10, 'bold')).pack(side=tk.LEFT, padx=10)

            if stats['yellow'] > 0:
                ttk.Label(stats_frame,
                          text=f"黄色预警：{stats['yellow']} 种",
                          font=('微软雅黑', 10, 'bold'),
                          foreground='#cc7700').pack(side=tk.LEFT, padx=10)

            if stats['red'] > 0:
                ttk.Label(stats_frame,
                          text=f"红色预警：{stats['red']} 种",
                          font=('微软雅黑', 10, 'bold'),
                          foreground='red').pack(side=tk.LEFT, padx=10)

            # 添加操作按钮
            btn_frame = ttk.Frame(parent)
            btn_frame.pack(fill=tk.X, padx=10, pady=5)

            def export_warning():
                """导出预警数据"""
                file_path = filedialog.asksaveasfilename(
                    defaultextension=".xlsx",
                    filetypes=[("Excel files", "*.xlsx")],
                    initialfile=f"库存预警_{datetime.now().strftime('%Y%m%d')}.xlsx"
                )

                if file_path:
                    try:
                        warning_df['预警等级'] = warning_df.apply(
                            lambda x: '红色预警' if x['剩余总数量'] < x['极限库存']
                            else ('黄色预警' if x['剩余总数量'] < x['预警数量'] else '正常'),
                            axis=1
                        )
                        warning_df.to_excel(file_path, index=False)
                        messagebox.showinfo("成功", f"预警数据已导出到：{file_path}")
                    except Exception as e:
                        messagebox.showerror("错误", f"导出失败：{str(e)}")

            ttk.Button(btn_frame, text="导出预警数据", command=export_warning).pack(side=tk.LEFT, padx=5)

        except Exception as e:
            error_frame = ttk.Frame(parent)
            error_frame.pack(fill=tk.BOTH, expand=True)
            ttk.Label(error_frame, text=f"加载预警信息失败：{str(e)}",
                      font=('微软雅黑', 12)).pack(pady=50)

    def show_transaction_query(self):
        """显示出入库记录查询"""
        if not self.main_app.check_file_exists():
            return

        for widget in self.main_app.right_frame.winfo_children():
            widget.destroy()

        main_frame = ttk.Frame(self.main_app.right_frame, padding="20")
        main_frame.pack(fill=tk.BOTH, expand=True)

        ttk.Label(main_frame, text="出入库记录查询", font=('微软雅黑', 16, 'bold')).pack(pady=10)

        # 查询条件框架
        condition_frame = ttk.LabelFrame(main_frame, text="查询条件", padding="15")
        condition_frame.pack(fill=tk.X, pady=10)

        # 物料信息行
        row1_frame = ttk.Frame(condition_frame)
        row1_frame.pack(fill=tk.X, pady=5)

        ttk.Label(row1_frame, text="物料编码：").pack(side=tk.LEFT)
        code_entry = ttk.Entry(row1_frame, width=20)
        code_entry.pack(side=tk.LEFT, padx=5)

        ttk.Label(row1_frame, text="物料名称：").pack(side=tk.LEFT, padx=(20, 0))
        name_entry = ttk.Entry(row1_frame, width=20)
        name_entry.pack(side=tk.LEFT, padx=5)

        # 日期范围行
        row2_frame = ttk.Frame(condition_frame)
        row2_frame.pack(fill=tk.X, pady=5)

        ttk.Label(row2_frame, text="开始日期：").pack(side=tk.LEFT)
        start_entry = ttk.Entry(row2_frame, width=15)
        start_entry.pack(side=tk.LEFT, padx=5)
        start_entry.insert(0, datetime.now().strftime('%Y-%m-01'))

        ttk.Label(row2_frame, text="结束日期：").pack(side=tk.LEFT, padx=(20, 0))
        end_entry = ttk.Entry(row2_frame, width=15)
        end_entry.pack(side=tk.LEFT, padx=5)
        end_entry.insert(0, datetime.now().strftime('%Y-%m-%d'))

        # 快捷日期按钮
        date_btn_frame = ttk.Frame(condition_frame)
        date_btn_frame.pack(fill=tk.X, pady=5)

        def set_date_range(days):
            from datetime import timedelta
            end = datetime.now()
            start = end - timedelta(days=days)
            start_entry.delete(0, tk.END)
            start_entry.insert(0, start.strftime('%Y-%m-%d'))
            end_entry.delete(0, tk.END)
            end_entry.insert(0, end.strftime('%Y-%m-%d'))

        ttk.Button(date_btn_frame, text="今日",
                   command=lambda: set_date_range(0)).pack(side=tk.LEFT, padx=2)
        ttk.Button(date_btn_frame, text="本周",
                   command=lambda: set_date_range(7)).pack(side=tk.LEFT, padx=2)
        ttk.Button(date_btn_frame, text="本月",
                   command=lambda: set_date_range(30)).pack(side=tk.LEFT, padx=2)
        ttk.Button(date_btn_frame, text="本季",
                   command=lambda: set_date_range(90)).pack(side=tk.LEFT, padx=2)

        # 记录类型
        row3_frame = ttk.Frame(condition_frame)
        row3_frame.pack(fill=tk.X, pady=5)

        ttk.Label(row3_frame, text="记录类型：").pack(side=tk.LEFT)
        type_var = tk.StringVar(value="all")
        ttk.Radiobutton(row3_frame, text="全部", variable=type_var, value="all").pack(side=tk.LEFT, padx=5)
        ttk.Radiobutton(row3_frame, text="入库记录", variable=type_var, value="in").pack(side=tk.LEFT, padx=5)
        ttk.Radiobutton(row3_frame, text="出库记录", variable=type_var, value="out").pack(side=tk.LEFT, padx=5)

        # 按钮框架
        btn_frame = ttk.Frame(main_frame)
        btn_frame.pack(fill=tk.X, pady=10)

        # 结果框架
        result_frame = ttk.LabelFrame(main_frame, text="查询结果", padding="10")
        result_frame.pack(fill=tk.BOTH, expand=True, pady=10)

        # 创建表格
        columns = ('序号', '物料编码', '物料名称', '操作类型', '数量', '单位', '日期', '操作人')
        result_tree = ttk.Treeview(result_frame, columns=columns, show='headings', height=15)

        column_widths = {
            '序号': 60,
            '物料编码': 120,
            '物料名称': 150,
            '操作类型': 80,
            '数量': 100,
            '单位': 60,
            '日期': 100,
            '操作人': 100
        }

        for col in columns:
            result_tree.heading(col, text=col)
            result_tree.column(col, width=column_widths.get(col, 100), anchor='center')

        # 滚动条
        vsb = ttk.Scrollbar(result_frame, orient="vertical", command=result_tree.yview)
        hsb = ttk.Scrollbar(result_frame, orient="horizontal", command=result_tree.xview)
        result_tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)

        result_tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        hsb.grid(row=1, column=0, sticky="ew")

        result_frame.grid_rowconfigure(0, weight=1)
        result_frame.grid_columnconfigure(0, weight=1)

        # 状态栏
        status_label = ttk.Label(main_frame, text="", font=('微软雅黑', 9))
        status_label.pack(fill=tk.X, pady=5)

        def do_query():
            """执行查询"""
            for item in result_tree.get_children():
                result_tree.delete(item)

            status_label.config(text="正在查询中...")
            self.root.update()

            def query_thread():
                try:
                    start_date = start_entry.get()
                    end_date = end_entry.get()
                    material_name = name_entry.get().strip()
                    material_code = code_entry.get().strip()

                    if type_var.get() == 'all':
                        sheets_to_query = ['入库清单', '出库清单']
                    elif type_var.get() == 'in':
                        sheets_to_query = ['入库清单']
                    else:
                        sheets_to_query = ['出库清单']

                    all_results = []
                    total_count = 0

                    for sheet in sheets_to_query:
                        # 从缓存获取数据
                        df = self._get_cached_dataframe(sheet)
                        if df is None:
                            continue

                        # 应用过滤条件
                        if material_name:
                            df = df[df['物料名称'].str.contains(material_name, na=False, case=False)]

                        if material_code:
                            df = df[df['物料编码'].astype(str).str.contains(material_code, na=False, case=False)]

                        # 日期过滤
                        date_col = '入库日期' if sheet == '入库清单' else '出库日期'
                        if date_col in df.columns:
                            df[date_col] = pd.to_datetime(df[date_col], errors='coerce')
                            mask = (df[date_col] >= start_date) & (df[date_col] <= end_date)
                            df = df[mask]

                        # 处理结果
                        for _, row in df.iterrows():
                            if sheet == '入库清单':
                                result = {
                                    '序号': row.get('序号', ''),
                                    '物料编码': row.get('物料编码', ''),
                                    '物料名称': row.get('物料名称', ''),
                                    '操作类型': '入库',
                                    '数量': row.get('入库数量', 0),
                                    '单位': row.get('单位', ''),
                                    '日期': row.get('入库日期', ''),
                                    '操作人': row.get('经手人', '')
                                }
                            else:
                                result = {
                                    '序号': row.get('序号', ''),
                                    '物料编码': row.get('物料编码', ''),
                                    '物料名称': row.get('物料名称', ''),
                                    '操作类型': '出库',
                                    '数量': row.get('出库数量', 0),
                                    '单位': row.get('单位', ''),
                                    '日期': row.get('出库日期', ''),
                                    '操作人': row.get('领用人', '')
                                }

                            # 格式化日期
                            if result['日期'] and pd.notna(result['日期']):
                                try:
                                    date_obj = pd.to_datetime(result['日期'])
                                    result['日期'] = date_obj.strftime('%Y-%m-%d')
                                except:
                                    pass

                            all_results.append(result)

                    # 按日期倒序排序
                    all_results.sort(key=lambda x: x['日期'], reverse=True)

                    # 插入数据
                    for result in all_results:
                        self.root.after(0, lambda r=result: result_tree.insert('', 'end', values=(
                            r['序号'],
                            r['物料编码'],
                            r['物料名称'],
                            r['操作类型'],
                            f"{float(r['数量']):,.0f}" if r['数量'] else '0',
                            r['单位'],
                            r['日期'],
                            r['操作人']
                        )))

                    total_count = len(all_results)

                    self.root.after(0, lambda: status_label.config(
                        text=f"查询完成，找到 {total_count} 条记录"))

                    if total_count == 0:
                        self.root.after(0, lambda: messagebox.showinfo("提示", "未找到匹配的记录！"))

                except Exception as e:
                    self.root.after(0, lambda: messagebox.showerror("错误", f"查询失败：{str(e)}"))
                finally:
                    self.root.after(0, lambda: status_label.config(text="就绪"))

            threading.Thread(target=query_thread, daemon=True).start()

        def export_results():
            """导出查询结果"""
            if len(result_tree.get_children()) == 0:
                messagebox.showwarning("警告", "没有可导出的数据！")
                return

            file_path = filedialog.asksaveasfilename(
                defaultextension=".xlsx",
                filetypes=[("Excel files", "*.xlsx")],
                initialfile=f"出入库记录_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
            )

            if file_path:
                try:
                    data = []
                    for item in result_tree.get_children():
                        values = result_tree.item(item)['values']
                        data.append({
                            '序号': values[0],
                            '物料编码': values[1],
                            '物料名称': values[2],
                            '操作类型': values[3],
                            '数量': values[4],
                            '单位': values[5],
                            '日期': values[6],
                            '操作人': values[7]
                        })

                    df = pd.DataFrame(data)
                    df.to_excel(file_path, index=False)
                    messagebox.showinfo("成功", f"数据已导出到：{file_path}")

                except Exception as e:
                    messagebox.showerror("错误", f"导出失败：{str(e)}")

        # 按钮
        ttk.Button(btn_frame, text="查询", command=do_query, width=12).pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame, text="导出结果", command=export_results, width=12).pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame, text="清空条件",
                   command=lambda: [name_entry.delete(0, tk.END),
                                    code_entry.delete(0, tk.END)], width=12).pack(side=tk.LEFT, padx=5)

        # 绑定回车键
        name_entry.bind('<Return>', lambda e: do_query())
        code_entry.bind('<Return>', lambda e: do_query())