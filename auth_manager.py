# -*- coding: utf-8 -*-
"""
账户管理模块
功能：用户注册、登录、密码加密、管理员密码验证
"""

import json
import hashlib
import os
from datetime import datetime


class AuthManager:
    """账户管理器"""
    
    def __init__(self, data_dir="."):
        """初始化账户管理器"""
        self.data_dir = data_dir
        self.users_file = os.path.join(data_dir, "users.json")
        self.config_file = os.path.join(data_dir, "config.json")
        self.admin_password = "456456"  # 默认管理员密码
        
        # 确保数据目录存在
        os.makedirs(data_dir, exist_ok=True)
        
        # 加载配置
        self.load_config()
        
        # 加载用户数据
        self.users = self.load_users()
    
    def load_config(self):
        """加载配置文件"""
        if os.path.exists(self.config_file):
            try:
                with open(self.config_file, 'r', encoding='utf-8') as f:
                    config = json.load(f)
                    self.admin_password = config.get('admin_password', '456456')
            except:
                pass
        else:
            # 创建默认配置
            self.save_config()
    
    def save_config(self):
        """保存配置文件"""
        config = {
            'admin_password': self.admin_password
        }
        with open(self.config_file, 'w', encoding='utf-8') as f:
            json.dump(config, f, ensure_ascii=False, indent=2)
    
    def load_users(self):
        """加载用户数据"""
        if os.path.exists(self.users_file):
            try:
                with open(self.users_file, 'r', encoding='utf-8') as f:
                    return json.load(f)
            except:
                return {}
        return {}
    
    def save_users(self):
        """保存用户数据"""
        with open(self.users_file, 'w', encoding='utf-8') as f:
            json.dump(self.users, f, ensure_ascii=False, indent=2)
    
    def hash_password(self, password):
        """密码加密"""
        return hashlib.sha256(password.encode('utf-8')).hexdigest()
    
    def register(self, username, password, admin_password):
        """注册新用户"""
        # 验证管理员密码
        if admin_password != self.admin_password:
            return False, "管理员密码错误"
        
        # 检查用户名是否已存在
        if username in self.users:
            return False, "用户名已存在"
        
        # 检查用户名和密码是否为空
        if not username or not password:
            return False, "用户名和密码不能为空"
        
        # 创建新用户
        self.users[username] = {
            'password': self.hash_password(password),
            'register_time': datetime.now().strftime('%Y-%m-%d %H:%M:%S')
        }
        
        # 保存用户数据
        self.save_users()
        
        return True, "注册成功"
    
    def login(self, username, password):
        """用户登录"""
        # 检查用户是否存在
        if username not in self.users:
            return False, "用户名不存在"
        
        # 验证密码
        if self.users[username]['password'] != self.hash_password(password):
            return False, "密码错误"
        
        return True, "登录成功"
    
    def verify_admin_password(self, password):
        """验证管理员密码"""
        return password == self.admin_password
    
    def change_admin_password(self, old_password, new_password):
        """修改管理员密码"""
        if old_password != self.admin_password:
            return False, "原密码错误"
        
        if not new_password:
            return False, "新密码不能为空"
        
        self.admin_password = new_password
        self.save_config()
        
        return True, "管理员密码修改成功"
    
    def get_all_users(self):
        """获取所有用户列表"""
        return list(self.users.keys())
