#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
本地Excel管理器
功能：读取多个目录中的Excel文件，按规则提取和合并数据，导出为Excel/Word/PDF
"""

import sys
import os
from pathlib import Path
from PyQt5.QtWidgets import (QApplication, QMainWindow, QWidget, QVBoxLayout, 
                             QHBoxLayout, QPushButton, QLabel, QFileDialog, 
                             QComboBox, QSpinBox, QCheckBox, QTextEdit, 
                             QGroupBox, QMessageBox, QProgressBar, QTableWidget,
                             QTableWidgetItem, QTabWidget, QScrollArea)
from PyQt5.QtCore import Qt, QThread, pyqtSignal
from PyQt5.QtGui import QFont, QIcon
import pandas as pd
import openpyxl
from docx import Document
from docx.shared import Inches, Pt
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib import colors
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from difflib import SequenceMatcher
import traceback
from auth_manager import AuthManager
from log_manager import LogManager
from auth_ui import LoginDialog
from log_viewer import LogViewerDialog, AdminPasswordDialog


class DataProcessor(QThread):
    """数据处理线程"""
    progress = pyqtSignal(int, str)
    finished = pyqtSignal(pd.DataFrame, str)
    error = pyqtSignal(str)
    
    def __init__(self, file_paths, mode, use_range, row_limit, col_limit):
        super().__init__()
        self.file_paths = file_paths
        self.mode = mode
        self.use_range = use_range
        self.row_limit = row_limit
        self.col_limit = col_limit
        
    def similar(self, a, b):
        """计算两个字符串的相似度"""
        return SequenceMatcher(None, a, b).ratio()
    
    def find_similar_columns(self, dfs):
        """找出所有数据框中相似的列名"""
        if not dfs:
            return {}
        
        # 收集所有列名
        all_columns = []
        for df in dfs:
            all_columns.extend(df.columns.tolist())
        
        # 去重
        unique_columns = list(set(all_columns))
        
        # 分组相似的列名
        column_groups = []
        used = set()
        
        for col in unique_columns:
            if col in used:
                continue
            group = [col]
            used.add(col)
            
            for other_col in unique_columns:
                if other_col not in used:
                    if self.similar(str(col).lower(), str(other_col).lower()) > 0.7:
                        group.append(other_col)
                        used.add(other_col)
            
            column_groups.append(group)
        
        # 创建映射字典
        column_mapping = {}
        for group in column_groups:
            main_name = group[0]
            for col_name in group:
                column_mapping[col_name] = main_name
        
        return column_mapping
    
    def read_excel_files(self):
        """读取所有Excel文件的所有sheet"""
        dfs = []
        file_names = []
        
        for i, path in enumerate(self.file_paths):
            if not path:
                continue
            
            try:
                if os.path.isdir(path):
                    # 读取目录中的所有Excel文件
                    excel_files = list(Path(path).glob("*.xlsx")) + list(Path(path).glob("*.xls"))
                    for excel_file in excel_files:
                        self.progress.emit(int((i / len(self.file_paths)) * 50), 
                                         f"正在读取: {excel_file.name}")
                        
                        # 读取所有sheet
                        excel_file_obj = pd.ExcelFile(excel_file)
                        sheet_names = excel_file_obj.sheet_names
                        
                        for sheet_name in sheet_names:
                            df = pd.read_excel(excel_file, sheet_name=sheet_name, header=None)
                            
                            # 应用范围限制
                            if self.use_range:
                                df = df.iloc[:self.row_limit, :self.col_limit]
                            
                            dfs.append(df)
                            # 文件名格式: "文件名-sheet名"
                            file_names.append(f"{excel_file.stem}-{sheet_name}")
                else:
                    # 读取单个文件的所有sheet
                    self.progress.emit(int((i / len(self.file_paths)) * 50), 
                                     f"正在读取: {os.path.basename(path)}")
                    
                    # 读取所有sheet
                    excel_file_obj = pd.ExcelFile(path)
                    sheet_names = excel_file_obj.sheet_names
                    
                    for sheet_name in sheet_names:
                        df = pd.read_excel(path, sheet_name=sheet_name, header=None)
                        
                        # 应用范围限制
                        if self.use_range:
                            df = df.iloc[:self.row_limit, :self.col_limit]
                        
                        dfs.append(df)
                        # 文件名格式: "文件名-sheet名"
                        file_names.append(f"{Path(path).stem}-{sheet_name}")
            except Exception as e:
                self.error.emit(f"读取文件失败 {path}: {str(e)}")
                return None, None
        
        return dfs, file_names
    def extract_mode(self, dfs, file_names):
        """提取模式：找出完全相同的单元格内容，提取包含该内容的整行数据"""
        self.progress.emit(60, "正在扫描所有单元格...")
        
        # 第一步：收集每个文件中所有单元格的值及其位置
        # 格式: {value: [(file_idx, row_idx, col_idx), ...]}
        value_positions = {}
        
        for file_idx, df in enumerate(dfs):
            for row_idx in range(len(df)):
                for col_idx in range(len(df.columns)):
                    val = df.iloc[row_idx, col_idx]
                    # 只处理非空且非NaN的值
                    if pd.notna(val) and str(val).strip() != '':
                        if val not in value_positions:
                            value_positions[val] = []
                        value_positions[val].append((file_idx, row_idx, col_idx))
            
            self.progress.emit(60 + file_idx * 5, f"已扫描: {file_names[file_idx]}")
        
        # 第二步：找出在所有文件中都出现的值（重复值）
        # 一个值是重复的，当且仅当它在每个文件中至少出现一次
        num_files = len(dfs)
        common_values = []
        
        for value, positions in value_positions.items():
            # 检查这个值在哪些文件中出现过
            files_with_value = set(pos[0] for pos in positions)
            # 如果在所有文件中都出现，则是重复值
            if len(files_with_value) == num_files:
                common_values.append(value)
        
        if not common_values:
            self.error.emit("未找到重复的数据项")
            return None
        
        self.progress.emit(70, f"找到 {len(common_values)} 个重复值，正在提取整行数据...")
        
        # 第三步：对于每个重复值，提取包含它的整行数据
        result_rows = []
        
        for value in common_values:
            positions = value_positions[value]
            
            # 按文件分组位置
            positions_by_file = {}
            for file_idx, row_idx, col_idx in positions:
                if file_idx not in positions_by_file:
                    positions_by_file[file_idx] = []
                positions_by_file[file_idx].append((row_idx, col_idx))
            
            # 对于每个文件中该值的每次出现，提取整行
            # 以第一个文件的出现为基准
            first_file_positions = positions_by_file.get(0, [])
            
            for row_idx, col_idx in first_file_positions:
                row_data = {'匹配值': value, '匹配列': col_idx}
                
                # 提取每个文件中该行的所有数据
                for file_idx, df in enumerate(dfs):
                    file_name = file_names[file_idx]
                    
                    # 在当前文件中找到该值所在的行
                    # 优先使用相同行号的数据
                    target_row_idx = row_idx
                    
                    # 检查该值是否在当前文件的相同位置
                    if file_idx in positions_by_file:
                        # 查找是否有相同位置的匹配
                        for r_idx, c_idx in positions_by_file[file_idx]:
                            if r_idx == row_idx and c_idx == col_idx:
                                target_row_idx = r_idx
                                break
                        else:
                            # 如果没有相同位置，取第一个出现
                            target_row_idx = positions_by_file[file_idx][0][0]
                    
                    # 提取该行的所有列数据
                    if target_row_idx < len(df):
                        for col_idx_iter in range(len(df.columns)):
                            col_name = f"列{col_idx_iter}({file_name})"
                            row_data[col_name] = df.iloc[target_row_idx, col_idx_iter]
                
                # 添加来源文件信息
                sources = [file_names[f_idx] for f_idx in positions_by_file.keys()]
                row_data['来源文件'] = ', '.join(sources)
                
                result_rows.append(row_data)
        
        if not result_rows:
            self.error.emit("未生成任何结果数据")
            return None
        
        self.progress.emit(90, "正在生成结果表格...")
        
        result_df = pd.DataFrame(result_rows)
        
        # 重新排列列顺序：匹配值 -> 匹配列 -> 各文件数据 -> 来源文件
        cols = ['匹配值', '匹配列']
        for file_name in file_names:
            for col_idx in range(max(len(df.columns) for df in dfs)):
                col_name = f"列{col_idx}({file_name})"
                if col_name in result_df.columns:
                    cols.append(col_name)
        cols.append('来源文件')
        
        # 只保留存在的列
        cols = [c for c in cols if c in result_df.columns]
        result_df = result_df[cols]
        
        return result_df
    def merge_mode(self, dfs, file_names):
        """表格合并模式：要求格式完全一致"""
        self.progress.emit(60, "正在检查表格格式...")
        
        # 检查所有表格的列是否完全一致
        first_columns = dfs[0].columns.tolist()
        for i, df in enumerate(dfs[1:], 1):
            if df.columns.tolist() != first_columns:
                self.error.emit(f"表格格式不一致！\n文件1列名: {first_columns}\n文件{i+1}列名: {df.columns.tolist()}")
                return None
        
        self.progress.emit(80, "正在合并表格...")
        
        # 为每个数据框添加来源文件列
        for i, df in enumerate(dfs):
            df['来源文件'] = file_names[i]
        
        # 合并所有数据框
        result_df = pd.concat(dfs, ignore_index=True)
        
        # 按所有列排序，使相同的数据排在一起
        sort_columns = [col for col in result_df.columns if col != '来源文件']
        result_df = result_df.sort_values(by=sort_columns)
        
        return result_df
    
    def find_differences(self, dfs, file_names):
        """找不同模式：对比多个表格，找出内容不一致的单元格"""
        self.progress.emit(60, "正在对比所有单元格...")
        
        if len(dfs) < 2:
            self.error.emit("找不同模式至少需要2个文件")
            return None
        
        # 第一步：确定对比的范围（取所有文件中最小的行列数）
        min_rows = min(len(df) for df in dfs)
        min_cols = min(len(df.columns) for df in dfs)
        
        self.progress.emit(65, f"对比范围: {min_rows}行 x {min_cols}列")
        
        # 第二步：逐个单元格对比
        differences = []
        
        for row_idx in range(min_rows):
            for col_idx in range(min_cols):
                # 收集所有文件在该位置的值
                values = []
                for df in dfs:
                    val = df.iloc[row_idx, col_idx]
                    values.append(val)
                
                # 检查是否所有值都相同
                # 使用字符串比较，同时处理NaN
                str_values = []
                for val in values:
                    if pd.isna(val):
                        str_values.append("<空>")
                    else:
                        str_values.append(str(val))
                
                # 如果不是所有值都相同，记录差异
                if len(set(str_values)) > 1:
                    diff_record = {
                        '位置': f"第{row_idx+1}行第{col_idx+1}列",
                        '行号': row_idx + 1,
                        '列号': col_idx + 1,
                    }
                    
                    # 添加每个文件的值
                    for i, file_name in enumerate(file_names):
                        diff_record[f'{file_name}'] = str_values[i]
                    
                    # 生成差异说明
                    unique_values = set(str_values)
                    if len(unique_values) == len(str_values):
                        diff_record['差异说明'] = "所有文件都不同"
                    else:
                        # 找出哪些文件不同
                        diff_files = []
                        most_common = max(set(str_values), key=str_values.count)
                        for i, val in enumerate(str_values):
                            if val != most_common:
                                diff_files.append(file_names[i])
                        diff_record['差异说明'] = f"{', '.join(diff_files)} 与其他文件不同"
                    
                    differences.append(diff_record)
            
            # 更新进度
            progress = 65 + int((row_idx / min_rows) * 25)
            self.progress.emit(progress, f"已对比 {row_idx+1}/{min_rows} 行")
        
        if not differences:
            self.error.emit("未发现任何差异，所有文件完全相同")
            return None
        
        self.progress.emit(90, f"发现 {len(differences)} 处差异，正在生成报告...")
        
        result_df = pd.DataFrame(differences)
        
        # 重新排列列顺序
        cols = ['位置', '行号', '列号']
        for file_name in file_names:
            cols.append(file_name)
        cols.append('差异说明')
        
        # 只保留存在的列
        cols = [c for c in cols if c in result_df.columns]
        result_df = result_df[cols]
        
        return result_df

    
    def run(self):
        """执行数据处理"""
        try:
            # 读取文件
            dfs, file_names = self.read_excel_files()
            if dfs is None or len(dfs) == 0:
                self.error.emit("未读取到任何Excel文件")
                return
            
            # 根据模式处理数据
            if self.mode == "提取模式":
                result_df = self.extract_mode(dfs, file_names)
            elif self.mode == "表格合并":
                result_df = self.merge_mode(dfs, file_names)
            else:  # 找不同
                result_df = self.find_differences(dfs, file_names)
            
            if result_df is not None:
                self.progress.emit(100, "处理完成！")
                self.finished.emit(result_df, f"成功处理 {len(dfs)} 个文件，共 {len(result_df)} 行数据")
        except Exception as e:
            self.error.emit(f"处理失败: {str(e)}\n{traceback.format_exc()}")
    
    def on_process_finished(self, result_df, message):
        """处理完成回调"""
        self.result_df = result_df
        self.result_table.setRowCount(min(100, len(result_df)))
        self.result_table.setColumnCount(len(result_df.columns))
        self.result_table.setHorizontalHeaderLabels([str(col) for col in result_df.columns])
        
        for i in range(min(100, len(result_df))):
            for j in range(len(result_df.columns)):
                value = result_df.iloc[i, j]
                self.result_table.setItem(i, j, QTableWidgetItem(str(value)))
        
        self.log(message)
        self.progress_bar.setValue(100)
        QMessageBox.information(self, "成功", message)
        
        # 记录日志
        mode = self.mode_combo.currentText()
        file_list = [path for path in self.file_paths if path]
        self.log_manager.add_log(
            username=self.current_user,
            operation_type="数据处理",
            file_list=file_list,
            mode=mode,
            result=message
        )




class ExcelManagerApp(QMainWindow):
    """主应用程序窗口"""
    
    def __init__(self):
        super().__init__()
        self.file_paths = [""] * 5
        self.result_df = None
        
        # 初始化账户和日志管理器
        self.auth_manager = AuthManager()
        self.log_manager = LogManager()
        self.current_user = None
        
        # 显示登录界面
        if not self.show_login():
            sys.exit(0)
        
        self.init_ui()
    

    def show_login(self):
        """显示登录界面"""
        login_dialog = LoginDialog(self.auth_manager)
        if login_dialog.exec_() == LoginDialog.Accepted:
            self.current_user = login_dialog.username
            return True
        return False
    
    def init_ui(self):
        """初始化用户界面"""
        self.setWindowTitle(f"本地Excel管理器 v1.0 - 当前用户: {self.current_user}")
        self.setGeometry(100, 100, 1000, 700)
        
        # 创建菜单栏
        menubar = self.menuBar()
        
        # 文件菜单
        file_menu = menubar.addMenu('文件')
        
        # 日志菜单
        log_menu = menubar.addMenu('日志')
        view_log_action = log_menu.addAction('查看日志')
        view_log_action.triggered.connect(self.view_logs)
        
        # 帮助菜单
        help_menu = menubar.addMenu('帮助')
        about_action = help_menu.addAction('关于')
        about_action.triggered.connect(self.show_about)
        
        # 创建中央部件
        central_widget = QWidget()
        self.setCentralWidget(central_widget)
        main_layout = QVBoxLayout(central_widget)
        
        # 标题
        title_label = QLabel("本地Excel管理器")
        title_font = QFont()
        title_font.setPointSize(16)
        title_font.setBold(True)
        title_label.setFont(title_font)
        title_label.setAlignment(Qt.AlignCenter)
        main_layout.addWidget(title_label)
        
        # 文件选择区域
        file_group = QGroupBox("1. 选择数据来源（文件或文件夹）")
        file_layout = QVBoxLayout()
        
        self.file_buttons = []
        self.file_labels = []
        
        for i in range(5):
            h_layout = QHBoxLayout()
            btn = QPushButton(f"选择来源 {i+1}")
            btn.clicked.connect(lambda checked, idx=i: self.select_file(idx))
            label = QLabel("未选择")
            label.setStyleSheet("color: gray;")
            
            h_layout.addWidget(btn)
            h_layout.addWidget(label, 1)
            
            self.file_buttons.append(btn)
            self.file_labels.append(label)
            file_layout.addLayout(h_layout)
        
        file_group.setLayout(file_layout)
        main_layout.addWidget(file_group)
        
        # 处理选项区域
        options_group = QGroupBox("2. 处理选项")
        options_layout = QVBoxLayout()
        
        # 模式选择
        mode_layout = QHBoxLayout()
        mode_layout.addWidget(QLabel("处理模式:"))
        self.mode_combo = QComboBox()
        self.mode_combo.addItems(["提取模式", "表格合并", "找不同"])
        self.mode_combo.setToolTip("提取模式：提取所有文件中都存在的单元格值\n表格合并：合并格式完全一致的表格\n找不同：对比多个表格，找出差异")
        mode_layout.addWidget(self.mode_combo)
        
        # 添加模式说明标签
        self.mode_desc_label = QLabel()
        self.mode_desc_label.setWordWrap(True)
        self.mode_desc_label.setStyleSheet("color: #666; font-size: 11px; padding: 5px;")
        mode_layout.addWidget(self.mode_desc_label)
        
        mode_layout.addStretch()
        options_layout.addLayout(mode_layout)
        
        # 连接模式选择信号
        self.mode_combo.currentTextChanged.connect(self.update_mode_description)
        # 初始化显示第一个模式的说明
        self.update_mode_description("提取模式")
        
        # 范围限制
        range_layout = QHBoxLayout()
        self.range_checkbox = QCheckBox("限制数据范围")
        self.range_checkbox.setToolTip("勾选后只处理指定行列范围的数据")
        range_layout.addWidget(self.range_checkbox)
        
        range_layout.addWidget(QLabel("前"))
        self.row_spinbox = QSpinBox()
        self.row_spinbox.setRange(1, 10000)
        self.row_spinbox.setValue(10)
        self.row_spinbox.setEnabled(False)
        range_layout.addWidget(self.row_spinbox)
        range_layout.addWidget(QLabel("行"))
        
        range_layout.addWidget(QLabel("前"))
        self.col_spinbox = QSpinBox()
        self.col_spinbox.setRange(1, 1000)
        self.col_spinbox.setValue(10)
        self.col_spinbox.setEnabled(False)
        range_layout.addWidget(self.col_spinbox)
        range_layout.addWidget(QLabel("列"))
        
        range_layout.addStretch()
        options_layout.addLayout(range_layout)
        
        self.range_checkbox.stateChanged.connect(self.toggle_range_options)
        
        options_group.setLayout(options_layout)
        main_layout.addWidget(options_group)
        
        # 开始处理按钮
        self.process_btn = QPushButton("开始处理")
        self.process_btn.setStyleSheet("background-color: #4CAF50; color: white; font-size: 14px; padding: 10px;")
        self.process_btn.clicked.connect(self.start_processing)
        main_layout.addWidget(self.process_btn)
        
        # 进度条
        self.progress_bar = QProgressBar()
        self.progress_bar.setVisible(False)
        main_layout.addWidget(self.progress_bar)
        
        # 结果显示区域
        result_group = QGroupBox("3. 处理结果")
        result_layout = QVBoxLayout()
        
        self.status_label = QLabel("等待处理...")
        self.status_label.setStyleSheet("color: blue;")
        result_layout.addWidget(self.status_label)
        
        # 创建选项卡
        self.result_tabs = QTabWidget()
        
        # 预览选项卡
        preview_widget = QWidget()
        preview_layout = QVBoxLayout(preview_widget)
        self.result_table = QTableWidget()
        self.result_table.setAlternatingRowColors(True)
        preview_layout.addWidget(self.result_table)
        self.result_tabs.addTab(preview_widget, "数据预览")
        
        # 日志选项卡
        log_widget = QWidget()
        log_layout = QVBoxLayout(log_widget)
        self.log_text = QTextEdit()
        self.log_text.setReadOnly(True)
        log_layout.addWidget(self.log_text)
        self.result_tabs.addTab(log_widget, "处理日志")
        
        result_layout.addWidget(self.result_tabs)
        
        # 导出按钮
        export_layout = QHBoxLayout()
        self.export_excel_btn = QPushButton("导出为Excel")
        self.export_excel_btn.clicked.connect(lambda: self.export_data("excel"))
        self.export_excel_btn.setEnabled(False)
        
        self.export_word_btn = QPushButton("导出为Word")
        self.export_word_btn.clicked.connect(lambda: self.export_data("word"))
        self.export_word_btn.setEnabled(False)
        
        self.export_pdf_btn = QPushButton("导出为PDF")
        self.export_pdf_btn.clicked.connect(lambda: self.export_data("pdf"))
        self.export_pdf_btn.setEnabled(False)
        
        export_layout.addWidget(self.export_excel_btn)
        export_layout.addWidget(self.export_word_btn)
        export_layout.addWidget(self.export_pdf_btn)
        export_layout.addStretch()
        
        result_layout.addLayout(export_layout)
        result_group.setLayout(result_layout)
        main_layout.addWidget(result_group)
        
        self.log("应用程序已启动，请选择数据来源")
    
    def update_mode_description(self, mode_text):
        """更新模式说明"""
        if mode_text == "提取模式":
            desc = ("🔍 提取模式：扫描整个表格，找出在所有文件中都存在的单元格值，"
                    "提取包含该值的整行数据，并横向合并展示。"
                    "支持多个sheet的读取和标注。")
        elif mode_text == "表格合并":
            desc = ("📋 表格合并：要求所有表格的行列格式完全一致，"
                    "将多个表格合并为一个，相同数据排列在一起。"
                    "适用于格式完全相同的表格。")
        else:  # 找不同
            desc = ("🔎 找不同：逐个单元格对比多个表格，找出内容不一致的单元格。"
                    "适用于检查表格修改和差异，快速定位变化的内容。"
                    "支持多个sheet的对比。")
        self.mode_desc_label.setText(desc)
    
    def toggle_range_options(self, state):
        """切换范围选项的启用状态"""
        enabled = state == Qt.Checked
        self.row_spinbox.setEnabled(enabled)
        self.col_spinbox.setEnabled(enabled)
    
    def select_file(self, index):
        """选择文件或文件夹"""
        # 创建文件对话框
        dialog = QFileDialog(self)
        dialog.setFileMode(QFileDialog.AnyFile)
        dialog.setOption(QFileDialog.DontUseNativeDialog, True)
        
        # 允许选择文件或目录
        file_view = dialog.findChild(QWidget, "fileTypeCombo")
        
        # 显示对话框
        choice = QMessageBox.question(self, "选择类型", 
                                      "请选择数据来源类型：\n\n是(Yes) = 选择文件夹\n否(No) = 选择文件",
                                      QMessageBox.Yes | QMessageBox.No)
        
        if choice == QMessageBox.Yes:
            # 选择文件夹
            path = QFileDialog.getExistingDirectory(self, f"选择文件夹 {index+1}")
        else:
            # 选择文件
            path, _ = QFileDialog.getOpenFileName(self, f"选择Excel文件 {index+1}", 
                                                  "", "Excel Files (*.xlsx *.xls)")
        
        if path:
            self.file_paths[index] = path
            self.file_labels[index].setText(path)
            self.file_labels[index].setStyleSheet("color: green;")
            self.log(f"已选择来源 {index+1}: {path}")
    
    def start_processing(self):
        """开始处理数据"""
        # 检查是否至少选择了一个来源
        selected_paths = [p for p in self.file_paths if p]
        if not selected_paths:
            QMessageBox.warning(self, "警告", "请至少选择一个数据来源！")
            return
        
        # 禁用按钮
        self.process_btn.setEnabled(False)
        self.progress_bar.setVisible(True)
        self.progress_bar.setValue(0)
        
        # 获取选项
        mode = self.mode_combo.currentText()
        use_range = self.range_checkbox.isChecked()
        row_limit = self.row_spinbox.value()
        col_limit = self.col_spinbox.value()
        
        self.log(f"开始处理，模式: {mode}, 范围限制: {use_range}")
        
        # 创建处理线程
        self.processor = DataProcessor(selected_paths, mode, use_range, row_limit, col_limit)
        self.processor.progress.connect(self.update_progress)
        self.processor.finished.connect(self.processing_finished)
        self.processor.error.connect(self.processing_error)
        self.processor.start()
    
    def update_progress(self, value, message):
        """更新进度"""
        self.progress_bar.setValue(value)
        self.status_label.setText(message)
        self.log(message)
    
    def processing_finished(self, result_df, message):
        """处理完成"""
        self.result_df = result_df
        self.status_label.setText(message)
        self.status_label.setStyleSheet("color: green;")
        self.log(message)
        
        # 显示结果
        self.display_result(result_df)
        
        # 启用导出按钮
        self.export_excel_btn.setEnabled(True)
        self.export_word_btn.setEnabled(True)
        self.export_pdf_btn.setEnabled(True)
        
        # 重新启用处理按钮
        self.process_btn.setEnabled(True)
        self.progress_bar.setVisible(False)
        
        QMessageBox.information(self, "成功", message)
    
    def processing_error(self, error_message):
        """处理错误"""
        self.status_label.setText("处理失败")
        self.status_label.setStyleSheet("color: red;")
        self.log(f"错误: {error_message}")
        
        self.process_btn.setEnabled(True)
        self.progress_bar.setVisible(False)
        
        QMessageBox.critical(self, "错误", error_message)
    
    def display_result(self, df):
        """显示结果数据"""
        # 设置表格
        self.result_table.setRowCount(min(len(df), 100))  # 最多显示100行
        self.result_table.setColumnCount(len(df.columns))
        self.result_table.setHorizontalHeaderLabels(df.columns.tolist())
        
        # 填充数据
        for i in range(min(len(df), 100)):
            for j, col in enumerate(df.columns):
                value = str(df.iloc[i, j])
                self.result_table.setItem(i, j, QTableWidgetItem(value))
        
        self.result_table.resizeColumnsToContents()
        
        if len(df) > 100:
            self.log(f"注意：结果共 {len(df)} 行，预览仅显示前100行")
    
    def export_data(self, format_type):
        """导出数据"""
        if self.result_df is None:
            QMessageBox.warning(self, "警告", "没有可导出的数据！")
            return
        
        # 选择保存路径
        if format_type == "excel":
            file_path, _ = QFileDialog.getSaveFileName(self, "保存Excel文件", 
                                                       "汇总报表.xlsx", 
                                                       "Excel Files (*.xlsx)")
        elif format_type == "word":
            file_path, _ = QFileDialog.getSaveFileName(self, "保存Word文件", 
                                                       "汇总报表.docx", 
                                                       "Word Files (*.docx)")
        else:  # pdf
            file_path, _ = QFileDialog.getSaveFileName(self, "保存PDF文件", 
                                                       "汇总报表.pdf", 
                                                       "PDF Files (*.pdf)")
        
        if not file_path:
            return
        
        try:
            if format_type == "excel":
                self.export_to_excel(file_path)
            elif format_type == "word":
                self.export_to_word(file_path)
            else:
                self.export_to_pdf(file_path)
            
            self.log(f"成功导出到: {file_path}")
            QMessageBox.information(self, "成功", f"数据已成功导出到:\n{file_path}")
        except Exception as e:
            error_msg = f"导出失败: {str(e)}"
            self.log(error_msg)
            QMessageBox.critical(self, "错误", error_msg)
    
    def export_to_excel(self, file_path):
        """导出为Excel"""
        self.result_df.to_excel(file_path, index=False, engine='openpyxl')
    
    def export_to_word(self, file_path):
        """导出为Word"""
        doc = Document()
        doc.add_heading('Excel数据汇总报表', 0)
        
        # 添加表格
        table = doc.add_table(rows=len(self.result_df) + 1, cols=len(self.result_df.columns))
        table.style = 'Light Grid Accent 1'
        
        # 添加表头
        for j, col in enumerate(self.result_df.columns):
            table.rows[0].cells[j].text = str(col)
        
        # 添加数据
        for i in range(len(self.result_df)):
            for j, col in enumerate(self.result_df.columns):
                table.rows[i + 1].cells[j].text = str(self.result_df.iloc[i, j])
        
        doc.save(file_path)
    
    def export_to_pdf(self, file_path):
        """导出为PDF"""
        # 创建PDF文档
        doc = SimpleDocTemplate(file_path, pagesize=landscape(A4))
        elements = []
        
        # 准备数据
        data = [self.result_df.columns.tolist()]
        for i in range(len(self.result_df)):
            row = [str(self.result_df.iloc[i, j]) for j in range(len(self.result_df.columns))]
            data.append(row)
        
        # 创建表格
        table = Table(data)
        table.setStyle(TableStyle([
            ('BACKGROUND', (0, 0), (-1, 0), colors.grey),
            ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
            ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
            ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
            ('FONTSIZE', (0, 0), (-1, 0), 10),
            ('BOTTOMPADDING', (0, 0), (-1, 0), 12),
            ('BACKGROUND', (0, 1), (-1, -1), colors.beige),
            ('GRID', (0, 0), (-1, -1), 1, colors.black)
        ]))
        
        elements.append(table)
        doc.build(elements)
    
    def log(self, message):
        """添加日志"""
        self.log_text.append(message)
    
    def view_logs(self):
        """查看日志（需要管理员密码）"""
        from log_viewer import LogViewerDialog, AdminPasswordDialog
        # 验证管理员密码
        password_dialog = AdminPasswordDialog(self.auth_manager)
        if password_dialog.exec_() == QDialog.Accepted:
            # 显示日志查看器
            log_viewer = LogViewerDialog(self.auth_manager, self.log_manager)
            log_viewer.exec_()
    
    def show_about(self):
        """显示关于信息"""
        QMessageBox.information(
            self,
            "关于",
            "本地Excel管理器 v5.1\n\n"
            "功能：\n"
            "- 提取模式：提取重复数据\n"
            "- 表格合并：合并相同格式表格\n"
            "- 找不同：对比表格差异\n"
            "- 账户系统：用户登录和注册\n"
            "- 日志记录：记录所有操作\n\n"
            f"当前用户: {self.current_user}"
        )


def main():
    """主函数"""
    app = QApplication(sys.argv)
    window = ExcelManagerApp()
    window.show()
    sys.exit(app.exec_())


if __name__ == '__main__':
    main()
