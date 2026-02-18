# -*- coding: utf-8 -*-
"""
日志管理模块
功能：记录用户操作日志、查询日志
"""

import json
import os
from datetime import datetime


class LogManager:
    """日志管理器"""
    
    def __init__(self, data_dir="."):
        """初始化日志管理器"""
        self.data_dir = data_dir
        self.log_file = os.path.join(data_dir, "operation_logs.json")
        
        # 确保数据目录存在
        os.makedirs(data_dir, exist_ok=True)
        
        # 加载日志数据
        self.logs = self.load_logs()
    
    def load_logs(self):
        """加载日志数据"""
        if os.path.exists(self.log_file):
            try:
                with open(self.log_file, 'r', encoding='utf-8') as f:
                    return json.load(f)
            except:
                return []
        return []
    
    def save_logs(self):
        """保存日志数据"""
        with open(self.log_file, 'w', encoding='utf-8') as f:
            json.dump(self.logs, f, ensure_ascii=False, indent=2)
    
    def add_log(self, username, operation_type, file_list, mode, result):
        """添加操作日志"""
        log_entry = {
            'username': username,
            'login_time': datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
            'operation_type': operation_type,  # 如：数据处理、导出等
            'mode': mode,  # 提取模式、表格合并、找不同
            'files': file_list,  # 对比的文件列表
            'result': result,  # 操作结果
            'timestamp': datetime.now().strftime('%Y-%m-%d %H:%M:%S')
        }
        
        self.logs.append(log_entry)
        self.save_logs()
    
    def get_all_logs(self):
        """获取所有日志"""
        return self.logs
    
    def get_logs_by_user(self, username):
        """获取指定用户的日志"""
        return [log for log in self.logs if log['username'] == username]
    
    def get_logs_by_date(self, date_str):
        """获取指定日期的日志"""
        return [log for log in self.logs if log['timestamp'].startswith(date_str)]
    
    def clear_logs(self):
        """清空所有日志"""
        self.logs = []
        self.save_logs()
