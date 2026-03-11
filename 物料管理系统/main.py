import os
import tkinter as tk
from tkinter import ttk, messagebox
from datetime import datetime
from utils.file_selector import FileSelector
from utils.query_module import QueryModule
from utils.operation_module import OperationModule
from utils.file_cleaner import FileCleaner
from utils.cache_manager import CacheManager
from utils.queue_manager import QueueManager

os.environ["TK_SILENCE_DEPRECATION"] = "1"


class MaterialManagementSystem:
    def __init__(self, root):
        self.root = root
        self.root.title("物料管理系统")
        self.root.geometry("1000x700")
        self.excel_file = None
        self.current_canvas = None  # 跟踪当前的canvas

        # 初始化缓存管理器
        self.cache_manager = CacheManager(self)

        # 初始化队列管理器（依赖缓存管理器）
        self.queue_manager = QueueManager(self.cache_manager)

        # 添加 operation_queue 属性，指向 queue_manager 的 operation_queue
        self.operation_queue = self.queue_manager.operation_queue

        # 先显示主窗口（但不显示内容），确保Tkinter正常运作
        self.root.deiconify()
        self.root.update()

        # 初始化其他模块
        self.file_selector = FileSelector(self)
        self.query_module = QueryModule(self)
        self.operation_module = OperationModule(self)
        self.file_cleaner = FileCleaner(self)

        # 立即显示文件选择窗口
        self.show_file_selection()

    # ==================== 文件选择相关 ====================
    def show_file_selection(self):
        """显示文件选择窗口"""
        self.file_selector.show_file_selection()

    def set_excel_file(self, file_path):
        """设置Excel文件路径并缓存关键表信息"""
        self.excel_file = file_path
        self.cache_manager.cache_sheet_info(file_path)
        # 确保主窗口显示
        self.root.deiconify()
        self.root.lift()
        self.create_main_interface()

    # ==================== 缓存管理代理方法 ====================
    def get_sheet_info(self, sheet_name):
        return self.cache_manager.get_sheet_info(sheet_name)

    def get_sheet_headers(self, sheet_name):
        return self.cache_manager.get_sheet_headers(sheet_name)

    def get_sheet_last_row(self, sheet_name):
        return self.cache_manager.get_sheet_last_row(sheet_name)

    def get_sheet_max_serial(self, sheet_name):
        return self.cache_manager.get_sheet_max_serial(sheet_name)

    def get_material_row(self, sheet_name, material_name):
        return self.cache_manager.get_material_row(sheet_name, material_name)

    def refresh_cache(self):
        if self.excel_file and os.path.exists(self.excel_file):
            self.cache_manager.refresh_cache(self.excel_file)
            messagebox.showinfo("成功", "缓存已刷新")
            return True
        return False

    # ==================== 队列管理代理方法 ====================
    def add_to_queue(self, queue_type, data):
        return self.queue_manager.add_to_queue(queue_type, data)

    def get_queue_size(self, queue_type=None):
        return self.queue_manager.get_queue_size(queue_type)

    def clear_queue(self):
        self.queue_manager.clear_queue()
        # 更新 operation_queue 引用
        self.operation_queue = self.queue_manager.operation_queue

    def has_pending_updates(self):
        return self.queue_manager.has_pending_updates()

    def get_queue_summary(self):
        return self.queue_manager.get_queue_summary()

    # ==================== 文件检查 ====================
    def check_file_exists(self):
        """检查文件是否存在并验证缓存"""
        if not self.excel_file or not os.path.exists(self.excel_file):
            messagebox.showerror("错误", "数据文件不存在，请重新选择！")
            self.reselect_file()
            return False

        if self.cache_manager.is_file_modified(self.excel_file):
            result = messagebox.askyesno("文件已修改",
                                         "检测到文件已被外部修改，是否重新加载缓存？")
            if result:
                self.refresh_cache()

        return True

    def reselect_file(self):
        """重新选择文件"""
        result = messagebox.askyesno("确认", "重新选择文件将关闭当前数据，是否继续？")
        if result:
            self.clear_queue()
            # 重新初始化缓存管理器
            self.cache_manager = CacheManager(self)
            self.queue_manager = QueueManager(self.cache_manager)
            self.operation_queue = self.queue_manager.operation_queue  # 更新引用
            self.current_canvas = None  # 重置canvas引用
            # 清空当前界面
            for widget in self.root.winfo_children():
                widget.destroy()
            # 重新显示文件选择窗口
            self.show_file_selection()

    def commit_all(self, parent_window=None, callback=None):
        """提交所有缓存数据到Excel"""
        from utils.operation_module import CommitWorker
        import threading

        if not self.has_pending_updates():
            messagebox.showinfo("提示", "没有需要提交的数据")
            if callback:
                callback(False)
            return False

        worker = CommitWorker(self, parent_window)
        thread = threading.Thread(target=worker.commit)
        thread.daemon = True
        thread.start()
        return True

    # ==================== 主界面设计 ====================
    def create_main_interface(self):
        """创建主界面"""
        # 创建菜单栏
        menubar = tk.Menu(self.root)
        self.root.config(menu=menubar)

        # 文件菜单
        file_menu = tk.Menu(menubar, tearoff=0)
        menubar.add_cascade(label="文件", menu=file_menu)
        file_menu.add_command(label="重新选择Excel文件", command=self.reselect_file)
        file_menu.add_command(label="刷新缓存", command=self.refresh_cache)
        file_menu.add_command(label="备份数据", command=self.backup_data)
        file_menu.add_separator()
        file_menu.add_command(label="退出", command=self.root.quit)

        # 查看菜单
        view_menu = tk.Menu(menubar, tearoff=0)
        menubar.add_cascade(label="查看", menu=view_menu)
        view_menu.add_command(label="缓存信息", command=self.show_cache_info)
        view_menu.add_command(label="队列信息", command=self.show_queue_info)

        # 数据管理菜单
        data_menu = tk.Menu(menubar, tearoff=0)
        menubar.add_cascade(label="出入库操作", menu=data_menu)
        data_menu.add_command(label="仓库材料入库",
                              command=lambda: self.show_operation_interface('warehouse', 'in'))
        data_menu.add_command(label="仓库材料出库",
                              command=lambda: self.show_operation_interface('warehouse', 'out'))
        data_menu.add_separator()
        data_menu.add_command(label="低值易耗入库",
                              command=lambda: self.show_operation_interface('consumable', 'in'))
        data_menu.add_command(label="低值易耗出库",
                              command=lambda: self.show_operation_interface('consumable', 'out'))

        # 查询菜单
        query_menu = tk.Menu(menubar, tearoff=0)
        menubar.add_cascade(label="物料查询", menu=query_menu)
        query_menu.add_command(label="按物料名称查询",
                               command=lambda: self.query_module.show_query_interface('name'))
        query_menu.add_command(label="按物料编码查询",
                               command=lambda: self.query_module.show_query_interface('code'))
        query_menu.add_command(label="库存预警查询",
                               command=self.query_module.show_stock_warning)
        query_menu.add_separator()
        query_menu.add_command(label="出入库记录查询",
                               command=self.query_module.show_transaction_query)

        # 创建主内容区域
        self.create_content_area()

        # 创建状态栏
        self.create_status_bar()

    def create_content_area(self):
        """创建主内容区域"""
        # 使用PanedWindow分割区域
        self.paned = ttk.PanedWindow(self.root, orient=tk.HORIZONTAL)
        self.paned.pack(fill=tk.BOTH, expand=True, padx=5, pady=5)

        # 左侧导航面板
        left_frame = ttk.Frame(self.paned, width=200)
        self.paned.add(left_frame, weight=1)

        # 导航面板标题
        ttk.Label(left_frame, text="快捷查询", font=('微软雅黑', 12, 'bold')).pack(pady=10)

        # 查询快捷按钮
        query_buttons = [
            ("按名称查询", 'name'),
            ("按编码查询", 'code'),
            ("库存预警", 'warning'),
            ("出入库记录", 'transaction')
        ]

        for text, q_type in query_buttons:
            if q_type == 'warning':
                btn = ttk.Button(left_frame, text=text,
                                 command=self.query_module.show_stock_warning)
            elif q_type == 'transaction':
                btn = ttk.Button(left_frame, text=text,
                                 command=self.query_module.show_transaction_query)
            else:
                btn = ttk.Button(left_frame, text=text,
                                 command=lambda t=q_type: self.query_module.show_query_interface(t))
            btn.pack(fill=tk.X, padx=10, pady=2)

        # 添加快捷入出库区域分隔线
        ttk.Separator(left_frame, orient='horizontal').pack(fill=tk.X, padx=10, pady=5)
        ttk.Label(left_frame, text="快捷入/出库", font=('微软雅黑', 10, 'bold')).pack(pady=5)

        # 入库按钮
        ttk.Button(left_frame, text="仓库材料入库",
                   command=lambda: self.show_operation_interface('warehouse', 'in')).pack(fill=tk.X,
                                                                                          padx=10,
                                                                                          pady=2)
        ttk.Button(left_frame, text="低值易耗入库",
                   command=lambda: self.show_operation_interface('consumable', 'in')).pack(fill=tk.X,
                                                                                           padx=10,
                                                                                           pady=2)

        # 出库按钮
        ttk.Button(left_frame, text="仓库材料出库",
                   command=lambda: self.show_operation_interface('warehouse', 'out')).pack(fill=tk.X,
                                                                                           padx=10,
                                                                                           pady=2)
        ttk.Button(left_frame, text="低值易耗出库",
                   command=lambda: self.show_operation_interface('consumable', 'out')).pack(fill=tk.X,
                                                                                            padx=10,
                                                                                            pady=2)

        # 添加文件整理区域分隔线
        ttk.Separator(left_frame, orient='horizontal').pack(fill=tk.X, padx=10, pady=5)
        ttk.Label(left_frame, text="文件整理", font=('微软雅黑', 10, 'bold')).pack(pady=5)

        # 添加文件内容整理按钮
        ttk.Button(left_frame, text="文件内容整理",
                   command=self.file_cleaner.clean_excel_data).pack(fill=tk.X, padx=10, pady=2)

        # 右侧内容面板
        self.right_frame = ttk.Frame(self.paned)
        self.paned.add(self.right_frame, weight=4)

        # 创建默认显示内容
        self.create_welcome_view()

    # ==================== 出入库操作界面设计 ====================
    def show_operation_interface(self, sheet_type, operation):
        """显示出入库操作界面（在主界面右侧）"""
        if not self.check_file_exists():
            return

        # 清空右侧框架
        for widget in self.right_frame.winfo_children():
            widget.destroy()

        # 创建操作界面
        self.create_operation_interface(self.right_frame, sheet_type, operation)

    def create_operation_interface(self, parent, sheet_type, operation):
        """创建出入库操作界面"""
        # 主框架
        main_frame = ttk.Frame(parent, padding="20")
        main_frame.pack(fill=tk.BOTH, expand=True)

        # 标题
        op_type_text = "入库" if operation == 'in' else "出库"
        sheet_type_text = "仓库材料" if sheet_type == 'warehouse' else "低值易耗品"
        title = f"{sheet_type_text}{op_type_text}操作"
        ttk.Label(main_frame, text=title, font=('微软雅黑', 16, 'bold')).pack(pady=(0, 20))

        # 创建滚动框架
        canvas = tk.Canvas(main_frame, borderwidth=0, highlightthickness=0)
        scrollbar = ttk.Scrollbar(main_frame, orient="vertical", command=canvas.yview)
        scrollable_frame = ttk.Frame(canvas)

        scrollable_frame.bind(
            "<Configure>",
            lambda e: canvas.configure(scrollregion=canvas.bbox("all"))
        )

        canvas.create_window((0, 0), window=scrollable_frame, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)

        # 保存当前canvas引用
        self.current_canvas = canvas

        # 表单框架
        form_frame = ttk.LabelFrame(scrollable_frame, text="基本信息", padding="20")
        form_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)

        current_row = 0
        entries = {}  # 存储所有输入框

        # 操作类型提示
        ttk.Label(form_frame, text=f"操作类型：{sheet_type_text}",
                  font=('微软雅黑', 10, 'bold')).grid(
            row=current_row, column=0, columnspan=3, sticky=tk.W, pady=8)
        current_row += 1

        if operation == 'in':  # 入库操作界面
            current_row = self._create_in_interface(form_frame, entries, current_row)
        else:  # 出库操作界面
            current_row = self._create_out_interface(form_frame, entries, current_row)

        # 按钮区域
        self._create_operation_buttons(form_frame, entries, sheet_type, operation, parent)

        # 放置Canvas和Scrollbar
        canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

        # 绑定鼠标滚轮
        def _on_mousewheel(event):
            # 检查canvas是否还存在
            if self.current_canvas and self.current_canvas.winfo_exists():
                try:
                    self.current_canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")
                except:
                    pass  # 忽略错误

        # 绑定滚轮事件到整个窗口
        canvas.bind_all("<MouseWheel>", _on_mousewheel)

        # 当框架被销毁时，解除绑定
        def _on_destroy():
            canvas.unbind_all("<MouseWheel>")
            self.current_canvas = None

        main_frame.bind("<Destroy>", lambda e: _on_destroy())

    def _create_in_interface(self, form_frame, entries, start_row):
        """创建入库操作界面"""
        current_row = start_row

        # 入库日期
        ttk.Label(form_frame, text="入库日期：", font=('微软雅黑', 10, 'bold')).grid(
            row=current_row, column=0, sticky=tk.W, pady=8)
        date_entry = ttk.Entry(form_frame, width=25)
        date_entry.grid(row=current_row, column=1, sticky=tk.W, pady=8, padx=5)
        date_entry.insert(0, datetime.now().strftime('%Y-%m-%d'))
        entries['date'] = date_entry
        current_row += 1

        # 物料类型
        ttk.Label(form_frame, text="物料类型：").grid(
            row=current_row, column=0, sticky=tk.W, pady=8)
        type_entry = ttk.Entry(form_frame, width=25)
        type_entry.grid(row=current_row, column=1, sticky=tk.W, pady=8, padx=5)
        entries['type'] = type_entry
        current_row += 1

        # 物料名称
        ttk.Label(form_frame, text="物料名称：", font=('微软雅黑', 10, 'bold')).grid(
            row=current_row, column=0, sticky=tk.W, pady=8)
        name_entry = ttk.Entry(form_frame, width=38)
        name_entry.grid(row=current_row, column=1, columnspan=2, sticky=tk.W, pady=8, padx=5)
        entries['name'] = name_entry
        current_row += 1

        # 物料编码
        ttk.Label(form_frame, text="物料编码：", font=('微软雅黑', 10, 'bold')).grid(
            row=current_row, column=0, sticky=tk.W, pady=8)
        code_entry = ttk.Entry(form_frame, width=25)
        code_entry.grid(row=current_row, column=1, sticky=tk.W, pady=8, padx=5)
        entries['code'] = code_entry
        current_row += 1

        # 物料型号
        ttk.Label(form_frame, text="物料型号：").grid(
            row=current_row, column=0, sticky=tk.W, pady=8)
        model_entry = ttk.Entry(form_frame, width=25)
        model_entry.grid(row=current_row, column=1, sticky=tk.W, pady=8, padx=5)
        entries['model'] = model_entry
        current_row += 1

        # 单位
        ttk.Label(form_frame, text="单位：").grid(
            row=current_row, column=0, sticky=tk.W, pady=8)
        unit_entry = ttk.Entry(form_frame, width=25)
        unit_entry.grid(row=current_row, column=1, sticky=tk.W, pady=8, padx=5)
        entries['unit'] = unit_entry
        current_row += 1

        # 初期总数量
        ttk.Label(form_frame, text="初期总数量：").grid(
            row=current_row, column=0, sticky=tk.W, pady=8)
        initial_qty_entry = ttk.Entry(form_frame, width=25)
        initial_qty_entry.grid(row=current_row, column=1, sticky=tk.W, pady=8, padx=5)
        initial_qty_entry.insert(0, "0")
        entries['initial_qty'] = initial_qty_entry
        current_row += 1

        # 入库数量
        ttk.Label(form_frame, text="入库数量：", font=('微软雅黑', 10, 'bold')).grid(
            row=current_row, column=0, sticky=tk.W, pady=8)
        quantity_entry = ttk.Entry(form_frame, width=25)
        quantity_entry.grid(row=current_row, column=1, sticky=tk.W, pady=8, padx=5)
        entries['quantity'] = quantity_entry
        current_row += 1

        # 仓位
        ttk.Label(form_frame, text="仓位：").grid(
            row=current_row, column=0, sticky=tk.W, pady=8)
        location_entry = ttk.Entry(form_frame, width=25)
        location_entry.grid(row=current_row, column=1, sticky=tk.W, pady=8, padx=5)
        entries['location'] = location_entry
        current_row += 1

        # 单价
        ttk.Label(form_frame, text="单价：").grid(
            row=current_row, column=0, sticky=tk.W, pady=8)
        price_entry = ttk.Entry(form_frame, width=25)
        price_entry.grid(row=current_row, column=1, sticky=tk.W, pady=8, padx=5)
        entries['price'] = price_entry
        current_row += 1

        # 预警数量
        ttk.Label(form_frame, text="预警数量：").grid(
            row=current_row, column=0, sticky=tk.W, pady=8)
        warning_entry = ttk.Entry(form_frame, width=25)
        warning_entry.grid(row=current_row, column=1, sticky=tk.W, pady=8, padx=5)
        warning_entry.insert(0, "0")
        entries['warning'] = warning_entry
        current_row += 1

        # 极限库存
        ttk.Label(form_frame, text="极限库存：").grid(
            row=current_row, column=0, sticky=tk.W, pady=8)
        limit_entry = ttk.Entry(form_frame, width=25)
        limit_entry.grid(row=current_row, column=1, sticky=tk.W, pady=8, padx=5)
        limit_entry.insert(0, "0")
        entries['limit'] = limit_entry
        current_row += 1

        # 备注
        ttk.Label(form_frame, text="备注：").grid(
            row=current_row, column=0, sticky=tk.W, pady=8)
        remark_text = tk.Text(form_frame, height=4, width=40)
        remark_text.grid(row=current_row, column=1, columnspan=2, sticky=tk.W, pady=8, padx=5)
        entries['remark'] = remark_text
        current_row += 1

        return current_row

    def _create_out_interface(self, form_frame, entries, start_row):
        """创建出库操作界面"""
        current_row = start_row

        # 出库日期
        ttk.Label(form_frame, text="出库日期：", font=('微软雅黑', 10, 'bold')).grid(
            row=current_row, column=0, sticky=tk.W, pady=8)
        date_entry = ttk.Entry(form_frame, width=25)
        date_entry.grid(row=current_row, column=1, sticky=tk.W, pady=8, padx=5)
        date_entry.insert(0, datetime.now().strftime('%Y-%m-%d'))
        entries['date'] = date_entry
        current_row += 1

        # 物料名称
        ttk.Label(form_frame, text="物料名称：", font=('微软雅黑', 10, 'bold')).grid(
            row=current_row, column=0, sticky=tk.W, pady=8)
        name_entry = ttk.Entry(form_frame, width=38)
        name_entry.grid(row=current_row, column=1, columnspan=2, sticky=tk.W, pady=8, padx=5)
        entries['name'] = name_entry
        current_row += 1

        # 物料编码
        ttk.Label(form_frame, text="物料编码：", font=('微软雅黑', 10, 'bold')).grid(
            row=current_row, column=0, sticky=tk.W, pady=8)
        code_entry = ttk.Entry(form_frame, width=25)
        code_entry.grid(row=current_row, column=1, sticky=tk.W, pady=8, padx=5)
        entries['code'] = code_entry
        current_row += 1

        # 单位
        ttk.Label(form_frame, text="单位：").grid(
            row=current_row, column=0, sticky=tk.W, pady=8)
        unit_entry = ttk.Entry(form_frame, width=25)
        unit_entry.grid(row=current_row, column=1, sticky=tk.W, pady=8, padx=5)
        entries['unit'] = unit_entry
        current_row += 1

        # 当前库存
        ttk.Label(form_frame, text="当前库存：").grid(
            row=current_row, column=0, sticky=tk.W, pady=8)
        current_stock_entry = ttk.Entry(form_frame, width=25)
        current_stock_entry.grid(row=current_row, column=1, sticky=tk.W, pady=8, padx=5)
        current_stock_entry.insert(0, "0")
        current_stock_entry.config(state='readonly')
        entries['current_stock'] = current_stock_entry
        current_row += 1

        # 出库数量
        ttk.Label(form_frame, text="出库数量：", font=('微软雅黑', 10, 'bold')).grid(
            row=current_row, column=0, sticky=tk.W, pady=8)
        quantity_entry = ttk.Entry(form_frame, width=25)
        quantity_entry.grid(row=current_row, column=1, sticky=tk.W, pady=8, padx=5)
        entries['quantity'] = quantity_entry
        current_row += 1

        # 领用人
        ttk.Label(form_frame, text="领用人：").grid(
            row=current_row, column=0, sticky=tk.W, pady=8)
        person_entry = ttk.Entry(form_frame, width=25)
        person_entry.grid(row=current_row, column=1, sticky=tk.W, pady=8, padx=5)
        entries['person'] = person_entry
        current_row += 1

        return current_row

    def _create_operation_buttons(self, form_frame, entries, sheet_type, operation, parent):
        """创建操作按钮"""
        button_frame = ttk.Frame(form_frame)
        button_frame.grid(row=20, column=0, columnspan=3, pady=20)

        # 状态显示
        status_frame = ttk.Frame(form_frame)
        status_frame.grid(row=21, column=0, columnspan=3, pady=5)

        queue_size_var = tk.StringVar(value="当前缓存：0 条记录")
        queue_label = ttk.Label(status_frame, textvariable=queue_size_var,
                                font=('微软雅黑', 9), foreground='blue')
        queue_label.pack()

        def update_queue_display():
            size = self.get_queue_size()
            queue_size_var.set(f"当前缓存：{size} 条记录")
            queue_label.config(foreground='green' if size > 0 else 'blue')

        def save_to_cache_action():
            """保存到缓存 - 调用operation_module的处理逻辑"""
            if operation == 'in':
                success, serial = self.operation_module.save_in_to_cache(entries, sheet_type, self)
            else:
                success, serial = self.operation_module.save_out_to_cache(entries, sheet_type, self)

            if success:
                op_name = "入库" if operation == 'in' else "出库"
                messagebox.showinfo("成功", f"{op_name}数据已保存到缓存！\n{op_name}序号：{serial}")
                self._reset_form(entries, operation)
                update_queue_display()

        def commit_all_action():
            """提交所有缓存"""

            def after_commit(success):
                if success:
                    update_queue_display()
                    self.create_welcome_view()

            self.commit_all(parent, after_commit)

        def reset_form_action():
            self._reset_form(entries, operation)
            messagebox.showinfo("提示", "表单已重置")

        # 按钮
        ttk.Button(button_frame, text="💾 保存到缓存",
                   command=save_to_cache_action, width=15).pack(side=tk.LEFT, padx=5)
        ttk.Button(button_frame, text="📤 提交所有",
                   command=commit_all_action, width=15).pack(side=tk.LEFT, padx=5)
        ttk.Button(button_frame, text="🔄 重置",
                   command=reset_form_action, width=15).pack(side=tk.LEFT, padx=5)

        update_queue_display()

    def _reset_form(self, entries, operation):
        """重置表单"""
        for key, entry in entries.items():
            if key == 'remark':
                entry.delete("1.0", tk.END)
            elif key == 'date':
                entry.delete(0, tk.END)
                entry.insert(0, datetime.now().strftime('%Y-%m-%d'))
            elif key in ['initial_qty', 'warning', 'limit']:
                if isinstance(entry, ttk.Entry) and entry.cget('state') != 'readonly':
                    entry.delete(0, tk.END)
                    entry.insert(0, "0")
            elif key == 'current_stock':
                pass  # 只读字段不清空
            else:
                if isinstance(entry, ttk.Entry):
                    entry.delete(0, tk.END)

    # ==================== 欢迎界面 ====================
    def create_welcome_view(self):
        """创建欢迎界面"""
        for widget in self.right_frame.winfo_children():
            widget.destroy()

        welcome_frame = ttk.Frame(self.right_frame)
        welcome_frame.pack(fill=tk.BOTH, expand=True)

        title_label = ttk.Label(welcome_frame,
                                text="物料管理系统",
                                font=('微软雅黑', 24, 'bold'))
        title_label.pack(pady=50)

        info_text = """
欢迎使用物料管理系统

系统功能：
• 物料查询（按名称/编码）
• 库存预警查询
• 出入库记录查询
• 仓库材料入库/出库
• 低值易耗入库/出库
• 文件内容整理

请从左侧菜单选择操作
        """

        info_label = ttk.Label(welcome_frame,
                               text=info_text,
                               font=('微软雅黑', 12),
                               justify=tk.LEFT)
        info_label.pack(pady=20)

        if hasattr(self, 'excel_file') and self.excel_file:
            file_info = f"当前数据文件：{self.excel_file}"
            file_label = ttk.Label(welcome_frame,
                                   text=file_info,
                                   font=('微软雅黑', 10))
            file_label.pack(pady=10)

    # ==================== 状态栏 ====================
    def create_status_bar(self):
        """创建状态栏"""
        self.status_bar = ttk.Frame(self.root)
        self.status_bar.pack(side=tk.BOTTOM, fill=tk.X)

        self.status_label = ttk.Label(self.status_bar, text="就绪", relief=tk.SUNKEN, anchor=tk.W)
        self.status_label.pack(side=tk.LEFT, fill=tk.X, expand=True)

        self.time_label = ttk.Label(self.status_bar, text="", relief=tk.SUNKEN, width=20)
        self.time_label.pack(side=tk.RIGHT)

        self.update_time()

    def update_time(self):
        """更新时间显示"""
        current_time = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        self.time_label.config(text=current_time)
        self.root.after(1000, self.update_time)

    # ==================== 缓存信息界面 ====================
    def show_cache_info(self):
        """显示缓存信息"""
        if not self.check_file_exists():
            return

        cache_summary = self.cache_manager.get_cache_summary()

        info_window = tk.Toplevel(self.root)
        info_window.title("缓存信息")
        info_window.geometry("600x500")
        info_window.transient(self.root)

        frame = ttk.Frame(info_window, padding="20")
        frame.pack(fill=tk.BOTH, expand=True)

        ttk.Label(frame, text="数据表缓存信息", font=('微软雅黑', 14, 'bold')).pack(pady=10)

        file_info = f"""
文件路径：{cache_summary['path']}
文件名：{os.path.basename(cache_summary['path'])}
文件大小：{cache_summary['size'] / (1024 * 1024):.2f} MB
最后修改：{cache_summary['last_modified'].strftime('%Y-%m-%d %H:%M:%S') if cache_summary['last_modified'] else '未知'}
        """

        ttk.Label(frame, text=file_info, justify=tk.LEFT).pack(anchor=tk.W, pady=5)

        # 创建表格显示各表信息
        tree_frame = ttk.Frame(frame)
        tree_frame.pack(fill=tk.BOTH, expand=True, pady=10)

        columns = ('工作表', '行数', '表头数量', '物料映射', '状态')
        tree = ttk.Treeview(tree_frame, columns=columns, show='headings', height=6)

        tree.heading('工作表', text='工作表')
        tree.heading('行数', text='行数')
        tree.heading('表头数量', text='表头数量')
        tree.heading('物料映射', text='物料映射')
        tree.heading('状态', text='状态')

        tree.column('工作表', width=150)
        tree.column('行数', width=80)
        tree.column('表头数量', width=80)
        tree.column('物料映射', width=80)
        tree.column('状态', width=100)

        for sheet_name, info in cache_summary['sheets'].items():
            sheet_cache = self.cache_manager.get_sheet_info(sheet_name)
            material_count = len(sheet_cache.get('material_row_map', {})) if sheet_cache else 0
            status = "✓ 已缓存" if info['has_data'] else "✗ 无数据"
            tree.insert('', 'end', values=(
                sheet_name,
                info['row_count'],
                info['headers_count'],
                material_count,
                status
            ))

        scrollbar = ttk.Scrollbar(tree_frame, orient=tk.VERTICAL, command=tree.yview)
        tree.configure(yscrollcommand=scrollbar.set)

        tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

        ttk.Button(frame, text="关闭", command=info_window.destroy).pack(pady=10)

    # ==================== 队列信息界面 ====================
    def show_queue_info(self):
        """显示队列信息"""
        queue_summary = self.get_queue_summary()

        info_window = tk.Toplevel(self.root)
        info_window.title("队列信息")
        info_window.geometry("400x300")
        info_window.transient(self.root)

        frame = ttk.Frame(info_window, padding="20")
        frame.pack(fill=tk.BOTH, expand=True)

        ttk.Label(frame, text="操作队列信息", font=('微软雅黑', 14, 'bold')).pack(pady=10)

        info_text = f"""
入库清单：{queue_summary['入库清单']} 条记录
出库清单：{queue_summary['出库清单']} 条记录

仓库总台账：
  - 新增物料：{queue_summary['仓库总台账_新增']} 条
  - 更新物料：{queue_summary['仓库总台账_更新']} 条

低值易耗总台账：
  - 新增物料：{queue_summary['低值易耗总台账_新增']} 条
  - 更新物料：{queue_summary['低值易耗总台账_更新']} 条

━━━━━━━━━━━━━━━━━━━━
总计：{queue_summary['总计']} 条记录待提交
        """
        text_widget = tk.Text(frame, wrap=tk.WORD, height=12, width=40)
        text_widget.insert("1.0", info_text)
        text_widget.config(state=tk.DISABLED)
        text_widget.pack(fill=tk.BOTH, expand=True, pady=10)

        btn_frame = ttk.Frame(frame)
        btn_frame.pack(fill=tk.X, pady=5)

        def clear_queue_action():
            if messagebox.askyesno("确认", "确定要清空队列吗？"):
                self.clear_queue()
                info_window.destroy()
                messagebox.showinfo("成功", "队列已清空")

        ttk.Button(btn_frame, text="清空队列", command=clear_queue_action).pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame, text="关闭", command=info_window.destroy).pack(side=tk.LEFT, padx=5)

    # ==================== 备份功能 ====================
    def backup_data(self):
        """备份数据"""
        if not self.check_file_exists():
            return

        from tkinter import filedialog
        backup_path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel files", "*.xlsx")],
            initialfile=f"物料系统备份_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
        )

        if backup_path:
            try:
                import shutil
                shutil.copy2(self.excel_file, backup_path)
                messagebox.showinfo("成功", f"数据已备份到：{backup_path}")
            except Exception as e:
                messagebox.showerror("错误", f"备份失败：{str(e)}")


if __name__ == "__main__":
    root = tk.Tk()
    app = MaterialManagementSystem(root)
    root.mainloop()
