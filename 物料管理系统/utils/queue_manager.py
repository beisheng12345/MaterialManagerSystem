class QueueManager:
    """队列管理类 - 负责操作队列的管理"""
    def __init__(self, cache_manager):
        self.cache_manager = cache_manager
        self.operation_queue = self._init_queue_structure()

    def _init_queue_structure(self):
        """初始化队列结构"""
        return {
            '入库清单': [],
            '出库清单': [],
            '仓库总台账': {'updates': {}, 'new_rows': []},
            '低值易耗总台账': {'updates': {}, 'new_rows': []}
        }

    # ==================== 添加数据到队列 ====================

    def add_to_queue(self, queue_type, data):
        """添加数据到操作队列"""
        if queue_type in ['入库清单', '出库清单']:
            return self._add_to_inventory_queue(queue_type, data)
        elif queue_type in ['仓库总台账', '低值易耗总台账']:
            return self._add_to_ledger_queue(queue_type, data)
        return False

    def _add_to_inventory_queue(self, queue_type, data):
        """添加到清单队列"""
        max_serial = self.cache_manager.get_sheet_max_serial(queue_type)
        new_serial = max_serial + 1
        data['序号'] = new_serial
        self.operation_queue[queue_type].append(data)
        self.cache_manager.update_sheet_last_row(queue_type,
                                                 self.cache_manager.get_sheet_last_row(queue_type) + 1,
                                                 new_serial)
        return new_serial

    def _add_to_ledger_queue(self, queue_type, data):
        """添加到台账队列"""
        material_name = data.get('物料名称')
        if not material_name:
            return False

        existing_row = self.cache_manager.get_material_row(queue_type, material_name)

        if existing_row:
            # 更新现有物料
            if material_name not in self.operation_queue[queue_type]['updates']:
                self.operation_queue[queue_type]['updates'][material_name] = {}
            for key, value in data.items():
                if value is not None:
                    self.operation_queue[queue_type]['updates'][material_name][key] = value
        else:
            # 新增物料
            self.operation_queue[queue_type]['new_rows'].append(data)
            # 预分配行号（实际写入时确认）
            current_last_row = self.cache_manager.get_sheet_last_row(queue_type)
            self.cache_manager.update_material_row(queue_type, material_name, current_last_row + 1)

        return True

    # ==================== 队列查询方法 ====================

    def get_queue_size(self, queue_type=None):
        """获取队列大小"""
        if queue_type:
            if queue_type in ['入库清单', '出库清单']:
                return len(self.operation_queue[queue_type])
            elif queue_type in ['仓库总台账', '低值易耗总台账']:
                return (len(self.operation_queue[queue_type]['new_rows']) +
                        len(self.operation_queue[queue_type]['updates']))
        else:
            return self._get_total_queue_size()

    def _get_total_queue_size(self):
        """获取总队列大小"""
        total = 0
        for sheet in ['入库清单', '出库清单']:
            total += len(self.operation_queue[sheet])
        for sheet in ['仓库总台账', '低值易耗总台账']:
            total += len(self.operation_queue[sheet]['new_rows'])
            total += len(self.operation_queue[sheet]['updates'])
        return total

    def get_queue_items(self, queue_type):
        """获取队列中的项目"""
        return self.operation_queue.get(queue_type, [])

    def get_ledger_updates(self, sheet_name):
        """获取台账更新数据"""
        return self.operation_queue.get(sheet_name, {'updates': {}, 'new_rows': []})

    def has_pending_updates(self):
        """检查是否有待处理的更新"""
        return self.get_queue_size() > 0

    # ==================== 队列操作方法 ====================

    def clear_queue(self):
        """清空操作队列"""
        self.operation_queue = self._init_queue_structure()

    def remove_from_queue(self, queue_type, index_or_key):
        """从队列中移除指定项目"""
        if queue_type in ['入库清单', '出库清单']:
            if 0 <= index_or_key < len(self.operation_queue[queue_type]):
                self.operation_queue[queue_type].pop(index_or_key)
                return True
        elif queue_type in ['仓库总台账', '低值易耗总台账']:
            if isinstance(index_or_key, str):  # 物料名称
                if index_or_key in self.operation_queue[queue_type]['updates']:
                    del self.operation_queue[queue_type]['updates'][index_or_key]
                    return True
            elif isinstance(index_or_key, int):  # 新增行索引
                if 0 <= index_or_key < len(self.operation_queue[queue_type]['new_rows']):
                    self.operation_queue[queue_type]['new_rows'].pop(index_or_key)
                    return True
        return False

    # ==================== 队列数据导出 ====================

    def export_queue_data(self):
        """导出队列数据（用于提交）"""
        return {
            '入库清单': self.operation_queue['入库清单'].copy(),
            '出库清单': self.operation_queue['出库清单'].copy(),
            '仓库总台账': {
                'updates': self.operation_queue['仓库总台账']['updates'].copy(),
                'new_rows': self.operation_queue['仓库总台账']['new_rows'].copy()
            },
            '低值易耗总台账': {
                'updates': self.operation_queue['低值易耗总台账']['updates'].copy(),
                'new_rows': self.operation_queue['低值易耗总台账']['new_rows'].copy()
            }
        }

    def get_queue_summary(self):
        """获取队列摘要信息"""
        return {
            '入库清单': len(self.operation_queue['入库清单']),
            '出库清单': len(self.operation_queue['出库清单']),
            '仓库总台账_新增': len(self.operation_queue['仓库总台账']['new_rows']),
            '仓库总台账_更新': len(self.operation_queue['仓库总台账']['updates']),
            '低值易耗总台账_新增': len(self.operation_queue['低值易耗总台账']['new_rows']),
            '低值易耗总台账_更新': len(self.operation_queue['低值易耗总台账']['updates']),
            '总计': self.get_queue_size()
        }