# -*- coding: utf-8 -*-
"""
日志查看界面
"""

from PyQt5.QtWidgets import (QDialog, QVBoxLayout, QHBoxLayout, QLabel, 
                             QLineEdit, QPushButton, QMessageBox, QTableWidget,
                             QTableWidgetItem, QHeaderView, QTextEdit)
from PyQt5.QtCore import Qt
from PyQt5.QtGui import QFont
from log_manager import LogManager
from auth_manager import AuthManager


class LogViewerDialog(QDialog):
    """日志查看对话框"""
    
    def __init__(self, auth_manager, log_manager):
        super().__init__()
        self.auth_manager = auth_manager
        self.log_manager = log_manager
        self.init_ui()
    
    def init_ui(self):
        """初始化UI"""
        self.setWindowTitle("操作日志查看")
        self.resize(1000, 600)
        self.setModal(True)
        
        layout = QVBoxLayout()
        
        # 标题
        title = QLabel("操作日志")
        title.setFont(QFont("Arial", 14, QFont.Bold))
        title.setAlignment(Qt.AlignCenter)
        layout.addWidget(title)
        
        # 日志表格
        self.log_table = QTableWidget()
        self.log_table.setColumnCount(6)
        self.log_table.setHorizontalHeaderLabels([
            "用户名", "操作时间", "处理模式", "文件数量", "操作结果", "详细信息"
        ])
        
        # 设置列宽
        header = self.log_table.horizontalHeader()
        header.setSectionResizeMode(0, QHeaderView.ResizeToContents)
        header.setSectionResizeMode(1, QHeaderView.ResizeToContents)
        header.setSectionResizeMode(2, QHeaderView.ResizeToContents)
        header.setSectionResizeMode(3, QHeaderView.ResizeToContents)
        header.setSectionResizeMode(4, QHeaderView.Stretch)
        header.setSectionResizeMode(5, QHeaderView.ResizeToContents)
        
        # 设置行为
        self.log_table.setSelectionBehavior(QTableWidget.SelectRows)
        self.log_table.setEditTriggers(QTableWidget.NoEditTriggers)
        self.log_table.cellDoubleClicked.connect(self.show_log_detail)
        
        layout.addWidget(self.log_table)
        
        # 统计信息
        self.stats_label = QLabel()
        self.stats_label.setAlignment(Qt.AlignCenter)
        layout.addWidget(self.stats_label)
        
        # 按钮
        button_layout = QHBoxLayout()
        
        refresh_btn = QPushButton("刷新")
        refresh_btn.clicked.connect(self.load_logs)
        button_layout.addWidget(refresh_btn)
        
        clear_btn = QPushButton("清空日志")
        clear_btn.clicked.connect(self.clear_logs)
        button_layout.addWidget(clear_btn)
        
        close_btn = QPushButton("关闭")
        close_btn.clicked.connect(self.accept)
        button_layout.addWidget(close_btn)
        
        layout.addLayout(button_layout)
        
        self.setLayout(layout)
        
        # 加载日志
        self.load_logs()
    
    def load_logs(self):
        """加载日志"""
        logs = self.log_manager.get_all_logs()
        
        self.log_table.setRowCount(len(logs))
        
        for i, log in enumerate(logs):
            # 用户名
            self.log_table.setItem(i, 0, QTableWidgetItem(log.get('username', '')))
            
            # 操作时间
            self.log_table.setItem(i, 1, QTableWidgetItem(log.get('timestamp', '')))
            
            # 处理模式
            self.log_table.setItem(i, 2, QTableWidgetItem(log.get('mode', '')))
            
            # 文件数量
            file_count = len(log.get('files', []))
            self.log_table.setItem(i, 3, QTableWidgetItem(str(file_count)))
            
            # 操作结果
            self.log_table.setItem(i, 4, QTableWidgetItem(log.get('result', '')))
            
            # 详细信息按钮
            detail_btn = QPushButton("查看详情")
            detail_btn.clicked.connect(lambda checked, row=i: self.show_log_detail(row, 0))
            self.log_table.setCellWidget(i, 5, detail_btn)
        
        # 更新统计信息
        total_logs = len(logs)
        users = set(log.get('username', '') for log in logs)
        self.stats_label.setText(f"共 {total_logs} 条日志 | {len(users)} 个用户")
    
    def show_log_detail(self, row, column):
        """显示日志详情"""
        logs = self.log_manager.get_all_logs()
        if row >= len(logs):
            return
        
        log = logs[row]
        
        # 创建详情对话框
        detail_dialog = QDialog(self)
        detail_dialog.setWindowTitle("日志详情")
        detail_dialog.resize(600, 400)
        
        layout = QVBoxLayout()
        
        # 详情文本
        detail_text = QTextEdit()
        detail_text.setReadOnly(True)
        
        detail_content = f"""
用户名: {log.get('username', '')}
操作时间: {log.get('timestamp', '')}
处理模式: {log.get('mode', '')}
操作类型: {log.get('operation_type', '')}
操作结果: {log.get('result', '')}

对比的文件:
"""
        
        for i, file_path in enumerate(log.get('files', []), 1):
            detail_content += f"{i}. {file_path}\n"
        
        detail_text.setPlainText(detail_content)
        layout.addWidget(detail_text)
        
        # 关闭按钮
        close_btn = QPushButton("关闭")
        close_btn.clicked.connect(detail_dialog.accept)
        layout.addWidget(close_btn)
        
        detail_dialog.setLayout(layout)
        detail_dialog.exec_()
    
    def clear_logs(self):
        """清空日志"""
        reply = QMessageBox.question(
            self, 
            "确认", 
            "确定要清空所有日志吗？此操作不可恢复！",
            QMessageBox.Yes | QMessageBox.No
        )
        
        if reply == QMessageBox.Yes:
            self.log_manager.clear_logs()
            self.load_logs()
            QMessageBox.information(self, "成功", "日志已清空")


class AdminPasswordDialog(QDialog):
    """管理员密码验证对话框"""
    
    def __init__(self, auth_manager):
        super().__init__()
        self.auth_manager = auth_manager
        self.init_ui()
    
    def init_ui(self):
        """初始化UI"""
        self.setWindowTitle("管理员验证")
        self.setFixedSize(350, 150)
        self.setModal(True)
        
        layout = QVBoxLayout()
        layout.setSpacing(15)
        
        # 提示
        label = QLabel("请输入管理员密码以查看日志")
        label.setAlignment(Qt.AlignCenter)
        layout.addWidget(label)
        
        # 密码输入
        password_layout = QHBoxLayout()
        password_layout.addWidget(QLabel("管理员密码:"))
        self.password_input = QLineEdit()
        self.password_input.setEchoMode(QLineEdit.Password)
        self.password_input.setPlaceholderText("请输入管理员密码")
        self.password_input.returnPressed.connect(self.verify)
        password_layout.addWidget(self.password_input)
        layout.addLayout(password_layout)
        
        # 按钮
        button_layout = QHBoxLayout()
        
        confirm_btn = QPushButton("确认")
        confirm_btn.setFixedHeight(30)
        confirm_btn.clicked.connect(self.verify)
        button_layout.addWidget(confirm_btn)
        
        cancel_btn = QPushButton("取消")
        cancel_btn.setFixedHeight(30)
        cancel_btn.clicked.connect(self.reject)
        button_layout.addWidget(cancel_btn)
        
        layout.addLayout(button_layout)
        
        self.setLayout(layout)
    
    def verify(self):
        """验证密码"""
        password = self.password_input.text()
        
        if self.auth_manager.verify_admin_password(password):
            self.accept()
        else:
            QMessageBox.warning(self, "错误", "管理员密码错误")
            self.password_input.clear()
