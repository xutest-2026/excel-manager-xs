# XS测试版本 - 本地Excel管理器

一个功能强大的本地Excel数据处理工具，支持数据提取、表格合并、差异对比等功能。

## ✨ 主要功能

### 📊 三大数据处理模式

**1. 提取模式（方案A）**
- 横向合并多个Excel文件
- 智能列名模糊匹配（70%相似度）
- 支持范围限制和多sheet处理
- 自动标注源文件信息

**2. 表格合并**
- 垂直合并多个Excel文件
- 保持数据结构完整
- 支持多sheet合并

**3. 找不同（差异对比）**
- 对比两个Excel文件的差异
- 高亮显示不同之处
- 生成详细的差异报告

### 🔐 用户认证系统

- SHA256密码加密
- 多用户管理
- 管理员权限控制
- 安全的用户注册流程

### 📝 操作日志系统

- 完整的操作记录
- 记录用户、时间、操作内容
- 管理员密码保护
- 日志查看和导出功能

### 🎯 高级功能

- 5个文件/文件夹选择器
- 模糊列名匹配（70%相似度）
- 范围限制功能
- 多sheet支持
- 源文件标注
- 多格式导出（Excel/Word/PDF）

## 📦 安装说明

### 方法1：直接运行Python脚本

**环境要求**：
- Python 3.8 - 3.11
- Windows / Linux / macOS

**安装依赖**：
```bash
pip install PyQt5 openpyxl pandas python-docx reportlab
```

**运行程序**：
```bash
python excel_manager.py
```

### 方法2：打包为Windows可执行文件

**在Windows上**：

1. 安装依赖：
```bash
pip install PyQt5 openpyxl pandas python-docx reportlab pyinstaller
```

2. 运行打包脚本：
```bash
SimpleBuild.bat
```

3. 在 `dist` 文件夹获取 `ExcelManager.exe`

## 🚀 快速开始

### 1. 用户注册

首次使用需要注册账户：
- 输入用户名和密码
- 输入管理员密码（默认：456456）
- 点击注册

### 2. 登录系统

使用注册的用户名和密码登录

### 3. 选择处理模式

- **提取模式**：横向合并数据
- **表格合并**：垂直合并数据
- **找不同**：对比差异

### 4. 选择文件

- 使用文件选择器选择Excel文件
- 或使用文件夹选择器批量处理

### 5. 开始处理

点击"开始处理"按钮，等待完成

### 6. 导出结果

选择导出格式（Excel/Word/PDF）并保存

## 📋 文件结构

```
excel-manager/
├── excel_manager.py      # 主程序
├── auth_manager.py       # 认证管理模块
├── auth_ui.py           # 认证界面
├── log_manager.py       # 日志管理模块
├── log_viewer.py        # 日志查看界面
├── excel_manager.spec   # PyInstaller配置
├── SimpleBuild.bat      # Windows打包脚本
├── test_data/           # 测试数据
└── README.md            # 说明文档
```

## 🔧 技术栈

- **GUI框架**：PyQt5
- **Excel处理**：openpyxl, pandas
- **Word导出**：python-docx
- **PDF导出**：reportlab
- **打包工具**：PyInstaller
- **加密算法**：SHA256

## 🔐 默认密码

**管理员密码**：456456

用于：
- 用户注册
- 查看日志
- 清空日志

## 📝 更新日志

### v5.2 稳定版 (2026-02-18)

**Bug修复**：
- ✅ 修复 view_logs 方法位置错误
- ✅ 修复 show_about 方法位置错误
- ✅ 修复界面对齐问题（使用QFormLayout）
- ✅ 修复打包配置错误

**功能改进**：
- ✅ 优化用户界面布局
- ✅ 完善操作日志记录
- ✅ 改进错误处理机制

### v5.0 (2026-02-17)

**新增功能**：
- ✅ 用户认证系统
- ✅ 操作日志系统
- ✅ 管理员权限控制

### v4.0 (2026-02-16)

**新增功能**：
- ✅ 找不同功能
- ✅ 多格式导出
- ✅ 范围限制功能

## 📄 许可证

MIT License

## 👥 贡献

欢迎提交Issue和Pull Request！

## 📧 联系方式

如有问题或建议，请通过GitHub Issues联系。

---

© 2026 XS测试版本 - 本地Excel管理器
