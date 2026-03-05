# CSV → Excel 批量转换工具

一个简洁美观的 Mac 本地应用，支持批量将 CSV 文件转换为格式完整的 Excel（.xlsx）文件。

![界面预览](screenshot.png)

## ✨ 功能特点

- **批量转换**：一次选择多个 CSV 文件，批量处理
- **智能编码检测**：自动识别 UTF-8、GBK、GB2312 等编码，避免乱码
- **格式保护**：保持原始数据内容不变，转换后不损伤格式
- **Excel 美化**：标题行高亮、列宽自适应、固定标题行冻结
- **转换进度**：实时进度条 + 操作日志
- **深色主题**：简洁现代的深色 UI

## 🚀 快速开始

### 方式一：直接运行（推荐开发者）

```bash
# 1. 克隆仓库
git clone https://github.com/antonia-sz/csv-to-excel.git
cd csv-to-excel

# 2. 安装依赖
pip install -r requirements.txt

# 3. 运行
python main.py
```

### 方式二：打包为 .app（Mac 双击直接使用）

```bash
# 确保已安装依赖
pip install -r requirements.txt

# 执行打包脚本
chmod +x build.sh
./build.sh

# 打包完成后，双击 dist/CSV转Excel.app 即可使用
```

## 📦 依赖说明

| 依赖 | 作用 |
|------|------|
| pandas | 读取 CSV 文件 |
| openpyxl | 写入 Excel 文件 |
| chardet | 自动检测文件编码 |
| tkinterdnd2 | 拖拽支持（可选） |
| pyinstaller | 打包为 .app |

## 🖥️ 使用方式

1. 打开应用
2. 点击「**＋ 添加文件**」选择一个或多个 CSV 文件（或直接拖拽到顶部区域）
3. 点击「**选择**」设置输出目录（默认为 Downloads 文件夹）
4. 点击「**▶ 开始转换**」
5. 右侧日志区查看每个文件的转换结果
6. 完成后弹窗提示，前往输出目录查看 .xlsx 文件

## 📋 系统要求

- macOS 10.14+
- Python 3.9+（仅直接运行时需要）

## 📄 License

MIT
