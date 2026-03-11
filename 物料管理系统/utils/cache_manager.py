import os
import pandas as pd
from openpyxl import load_workbook
from datetime import datetime


class CacheManager:
    """缓存管理类 - 负责Excel文件的缓存信息管理"""

    def __init__(self, main_app):
        self.main_app = main_app
        self.file_cache = self._init_cache_structure()

    def _init_cache_structure(self):
        """初始化缓存结构"""
        return {
            'path': None,
            'last_modified': None,
            'size': None,
            'sheets': {
                '仓库总台账': self._init_sheet_cache('warehouse'),
                '低值易耗总台账': self._init_sheet_cache('warehouse'),
                '入库清单': self._init_sheet_cache('inventory'),
                '出库清单': self._init_sheet_cache('inventory')
            }
        }

    def _init_sheet_cache(self, sheet_type):
        """初始化工作表缓存结构"""
        if sheet_type == 'warehouse':
            return {
                'headers': [],
                'row_count': 0,
                'last_row': 4,
                'max_serial': 0,
                'material_row_map': {},
                'data': None
            }
        else:
            return {
                'headers': [],
                'row_count': 0,
                'last_row': 1,
                'max_serial': 0,
                'data': None
            }

    def cache_sheet_info(self, file_path):
        """缓存四个关键数据表的信息"""
        try:
            file_stat = os.stat(file_path)
            self.file_cache['path'] = file_path
            self.file_cache['last_modified'] = datetime.fromtimestamp(file_stat.st_mtime)
            self.file_cache['size'] = file_stat.st_size

            target_sheets = ['仓库总台账', '低值易耗总台账', '入库清单', '出库清单']
            wb = load_workbook(file_path)

            for sheet_name in target_sheets:
                if sheet_name in wb.sheetnames:
                    self._cache_single_sheet(wb, sheet_name, file_path)
                else:
                    self._reset_sheet_cache(sheet_name)

            wb.close()
            return True

        except Exception as e:
            print(f"缓存文件信息失败：{e}")
            return False

    def _cache_single_sheet(self, wb, sheet_name, file_path):
        """缓存单个工作表的信息"""
        try:
            ws = wb[sheet_name]

            if sheet_name in ['仓库总台账', '低值易耗总台账']:
                self._cache_warehouse_sheet(ws, sheet_name, file_path)
            else:
                self._cache_inventory_sheet(ws, sheet_name, file_path)

        except Exception as e:
            print(f"缓存 {sheet_name} 失败：{e}")
            self._reset_sheet_cache(sheet_name)

    def _cache_warehouse_sheet(self, ws, sheet_name, file_path):
        """缓存台账类工作表"""
        header_row = 4
        last_row = ws.max_row
        if last_row < header_row:
            last_row = header_row

        df = pd.read_excel(file_path, sheet_name=sheet_name, header=3)

        # 构建物料行号映射
        material_row_map = {}
        for idx, row in df.iterrows():
            material_name = row.get('物料名称')
            if pd.notna(material_name):
                actual_row = 5 + idx
                material_row_map[str(material_name)] = actual_row

        self.file_cache['sheets'][sheet_name]['material_row_map'] = material_row_map
        self.file_cache['sheets'][sheet_name]['headers'] = df.columns.tolist()
        self.file_cache['sheets'][sheet_name]['row_count'] = last_row - header_row
        self.file_cache['sheets'][sheet_name]['last_row'] = last_row
        self.file_cache['sheets'][sheet_name]['data'] = df.head(5).to_dict('records')

    def _cache_inventory_sheet(self, ws, sheet_name, file_path):
        """缓存清单类工作表"""
        header_row = 1
        last_row = ws.max_row
        if last_row < header_row:
            last_row = header_row

        df = pd.read_excel(file_path, sheet_name=sheet_name)

        if '序号' in df.columns:
            max_serial = df['序号'].max()
            if pd.notna(max_serial):
                self.file_cache['sheets'][sheet_name]['max_serial'] = int(max_serial)

        self.file_cache['sheets'][sheet_name]['headers'] = df.columns.tolist()
        self.file_cache['sheets'][sheet_name]['row_count'] = last_row - header_row
        self.file_cache['sheets'][sheet_name]['last_row'] = last_row
        self.file_cache['sheets'][sheet_name]['data'] = df.head(5).to_dict('records')

    def _reset_sheet_cache(self, sheet_name):
        """重置工作表缓存"""
        if '台账' in sheet_name:
            self.file_cache['sheets'][sheet_name] = self._init_sheet_cache('warehouse')
        else:
            self.file_cache['sheets'][sheet_name] = self._init_sheet_cache('inventory')

    # ==================== 缓存查询方法 ====================

    def get_sheet_info(self, sheet_name):
        """获取指定工作表的信息"""
        return self.file_cache['sheets'].get(sheet_name)

    def get_sheet_headers(self, sheet_name):
        """获取指定工作表的表头"""
        sheet_info = self.get_sheet_info(sheet_name)
        return sheet_info.get('headers', []) if sheet_info else []

    def get_sheet_last_row(self, sheet_name):
        """获取指定工作表的最后一行行号"""
        sheet_info = self.get_sheet_info(sheet_name)
        if sheet_info:
            return sheet_info.get('last_row', 4 if '台账' in sheet_name else 1)
        return 4 if '台账' in sheet_name else 1

    def get_sheet_max_serial(self, sheet_name):
        """获取指定工作表的最大序号"""
        sheet_info = self.get_sheet_info(sheet_name)
        return sheet_info.get('max_serial', 0) if sheet_info else 0

    def get_material_row(self, sheet_name, material_name):
        """从缓存获取物料所在行号"""
        sheet_info = self.get_sheet_info(sheet_name)
        if sheet_info and 'material_row_map' in sheet_info:
            return sheet_info['material_row_map'].get(str(material_name))
        return None

    def update_sheet_last_row(self, sheet_name, new_last_row, new_max_serial=None):
        """更新工作表的最后一行和最大序号"""
        if sheet_name in self.file_cache['sheets']:
            self.file_cache['sheets'][sheet_name]['last_row'] = new_last_row
            self.file_cache['sheets'][sheet_name]['row_count'] = new_last_row - (4 if '台账' in sheet_name else 1)

            if new_max_serial is not None:
                self.file_cache['sheets'][sheet_name]['max_serial'] = new_max_serial

    def update_material_row(self, sheet_name, material_name, row):
        """更新物料行号缓存"""
        if sheet_name in self.file_cache['sheets']:
            if 'material_row_map' not in self.file_cache['sheets'][sheet_name]:
                self.file_cache['sheets'][sheet_name]['material_row_map'] = {}
            self.file_cache['sheets'][sheet_name]['material_row_map'][str(material_name)] = row

    def is_file_modified(self, file_path):
        """检查文件是否被外部修改"""
        try:
            if not file_path or not os.path.exists(file_path):
                return True
            current_mtime = datetime.fromtimestamp(os.stat(file_path).st_mtime)
            return current_mtime != self.file_cache.get('last_modified')
        except:
            return True

    def refresh_cache(self, file_path):
        """刷新文件缓存"""
        if file_path and os.path.exists(file_path):
            return self.cache_sheet_info(file_path)
        return False

    def get_cache_summary(self):
        """获取缓存摘要信息"""
        return {
            'path': self.file_cache['path'],
            'last_modified': self.file_cache['last_modified'],
            'size': self.file_cache['size'],
            'sheets': {
                name: {
                    'row_count': info['row_count'],
                    'headers_count': len(info['headers']),
                    'has_data': info['data'] is not None
                }
                for name, info in self.file_cache['sheets'].items()
            }
        }