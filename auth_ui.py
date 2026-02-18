# -*- coding: utf-8 -*-
"""
登录和注册界面
"""

from PyQt5.QtWidgets import (QDialog, QVBoxLayout, QHBoxLayout, QLabel, 
                             QLineEdit, QPushButton, QMessageBox, QWidget, QFormLayout)
from PyQt5.QtCore import Qt
from PyQt5.QtGui import QFont
from auth_manager import AuthManager


class LoginDialog(QDialog):
    """登录对话框"""
    
    def __init__(self, auth_manager):
        super().__init__()
        self.auth_manager = auth_manager
        self.username = None
        self.init_ui()
    
    def init_ui(self):
        """初始化UI"""
        self.setWindowTitle("用户登录 - 本地Excel管理器")
        self.setFixedSize(400, 250)
        self.setModal(True)
        
        layout = QVBoxLayout()
        layout.setSpacing(15)
        
        # 标题
        title = QLabel("本地Excel管理器")
        title.setFont(QFont("Arial", 16, QFont.Bold))
        title.setAlignment(Qt.AlignCenter)
        layout.addWidget(title)
        
        subtitle = QLabel("请登录以继续使用")
        subtitle.setAlignment(Qt.AlignCenter)
        layout.addWidget(subtitle)
        
        layout.addSpacing(20)
        
        # 使用QFormLayout实现对齐
        form_layout = QFormLayout()
        form_layout.setLabelAlignment(Qt.AlignRight)
        form_layout.setFormAlignment(Qt.AlignCenter)
        form_layout.setHorizontalSpacing(10)
        
        # 用户名
        self.username_input = QLineEdit()
        self.username_input.setPlaceholderText("请输入用户名")
        self.username_input.setMinimumWidth(250)
        form_layout.addRow("用户名:", self.username_input)
        
        # 密码
        self.password_input = QLineEdit()
        self.password_input.setEchoMode(QLineEdit.Password)
        self.password_input.setPlaceholderText("请输入密码")
        self.password_input.setMinimumWidth(250)
        self.password_input.returnPressed.connect(self.login)
        form_layout.addRow("密码:", self.password_input)
        
        layout.addLayout(form_layout)
        
        layout.addSpacing(20)
        
        # 按钮
        button_layout = QHBoxLayout()
        
        login_btn = QPushButton("登录")
        login_btn.setFixedHeight(35)
        login_btn.clicked.connect(self.login)
        button_layout.addWidget(login_btn)
        
        register_btn = QPushButton("注册")
        register_btn.setFixedHeight(35)
        register_btn.clicked.connect(self.show_register)
        button_layout.addWidget(register_btn)
        
        layout.addLayout(button_layout)
        
        self.setLayout(layout)
    
    def login(self):
        """登录"""
        username = self.username_input.text().strip()
        password = self.password_input.text()
        
        if not username or not password:
            QMessageBox.warning(self, "警告", "用户名和密码不能为空")
            return
        
        success, message = self.auth_manager.login(username, password)
        
        if success:
            self.username = username
            QMessageBox.information(self, "成功", message)
            self.accept()
        else:
            QMessageBox.warning(self, "失败", message)
            self.password_input.clear()
    
    def show_register(self):
        """显示注册对话框"""
        register_dialog = RegisterDialog(self.auth_manager)
        if register_dialog.exec_() == QDialog.Accepted:
            QMessageBox.information(self, "提示", "注册成功，请登录")


class RegisterDialog(QDialog):
    """注册对话框"""
    
    def __init__(self, auth_manager):
        super().__init__()
        self.auth_manager = auth_manager
        self.init_ui()
    
    def init_ui(self):
        """初始化UI"""
        self.setWindowTitle("用户注册")
        self.setFixedSize(400, 300)
        self.setModal(True)
        
        layout = QVBoxLayout()
        layout.setSpacing(15)
        
        # 标题
        title = QLabel("用户注册")
        title.setFont(QFont("Arial", 14, QFont.Bold))
        title.setAlignment(Qt.AlignCenter)
        layout.addWidget(title)
        
        layout.addSpacing(10)
        
        # 使用QFormLayout实现对齐
        form_layout = QFormLayout()
        form_layout.setLabelAlignment(Qt.AlignRight)
        form_layout.setFormAlignment(Qt.AlignCenter)
        form_layout.setHorizontalSpacing(10)
        
        # 用户名
        self.username_input = QLineEdit()
        self.username_input.setPlaceholderText("请输入用户名")
        self.username_input.setMinimumWidth(220)
        form_layout.addRow("用户名:", self.username_input)
        
        # 密码
        self.password_input = QLineEdit()
        self.password_input.setEchoMode(QLineEdit.Password)
        self.password_input.setPlaceholderText("请输入密码")
        self.password_input.setMinimumWidth(220)
        form_layout.addRow("密码:", self.password_input)
        
        # 确认密码
        self.confirm_input = QLineEdit()
        self.confirm_input.setEchoMode(QLineEdit.Password)
        self.confirm_input.setPlaceholderText("请再次输入密码")
        self.confirm_input.setMinimumWidth(220)
        form_layout.addRow("确认密码:", self.confirm_input)
        
        # 管理员密码
        self.admin_input = QLineEdit()
        self.admin_input.setEchoMode(QLineEdit.Password)
        self.admin_input.setPlaceholderText("请输入管理员密码")
        self.admin_input.setMinimumWidth(220)
        self.admin_input.returnPressed.connect(self.register)
        form_layout.addRow("管理员密码:", self.admin_input)
        
        layout.addLayout(form_layout)
        
        # 提示
        hint = QLabel("注意：注册需要管理员密码")
        hint.setStyleSheet("color: #666; font-size: 11px;")
        hint.setAlignment(Qt.AlignCenter)
        layout.addWidget(hint)
        
        layout.addSpacing(10)
        
        # 按钮
        button_layout = QHBoxLayout()
        
        confirm_btn = QPushButton("确认注册")
        confirm_btn.setFixedHeight(35)
        confirm_btn.clicked.connect(self.register)
        button_layout.addWidget(confirm_btn)
        
        cancel_btn = QPushButton("取消")
        cancel_btn.setFixedHeight(35)
        cancel_btn.clicked.connect(self.reject)
        button_layout.addWidget(cancel_btn)
        
        layout.addLayout(button_layout)
        
        self.setLayout(layout)
    
    def register(self):
        """注册"""
        username = self.username_input.text().strip()
        password = self.password_input.text()
        confirm = self.confirm_input.text()
        admin_password = self.admin_input.text()
        
        # 验证输入
        if not username or not password or not admin_password:
            QMessageBox.warning(self, "警告", "所有字段都不能为空")
            return
        
        if password != confirm:
            QMessageBox.warning(self, "警告", "两次输入的密码不一致")
            self.confirm_input.clear()
            return
        
        # 注册
        success, message = self.auth_manager.register(username, password, admin_password)
        
        if success:
            QMessageBox.information(self, "成功", message)
            self.accept()
        else:
            QMessageBox.warning(self, "失败", message)
            if "管理员密码" in message:
                self.admin_input.clear()
