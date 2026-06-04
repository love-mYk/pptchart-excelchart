# PPT2Excel — PPT 图表数据提取工具

将 PowerPoint 中的图表数据一键提取为可编辑的 Excel 文件。

![Build](https://github.com/YOUR_USERNAME/ppt2excel/actions/workflows/build.yml/badge.svg)

## 功能

- 拖拽或点击选择 `.pptx` 文件
- 自动提取图表数据到 Excel 工作表
- 保留图表结构，数据可直接编辑
- 支持自定义输出目录
- 实时转换日志

## 下载使用（Windows 用户）

前往 [Releases](../../releases/latest) 页面，下载 `PPT2Excel-Windows.zip`，解压后双击 `PPT2Excel.exe` 即可运行，**无需安装 Python**。

**系统要求：** Windows 10 / 11（64位）

## 开发环境运行

```bash
# 1. 克隆仓库
git clone https://github.com/YOUR_USERNAME/ppt2excel.git
cd ppt2excel

# 2. 安装依赖
pip install -r requirements.txt

# 3. 启动 GUI
python app.py
```

## 手动打包为 Windows EXE

```bash
pip install pyinstaller
pyinstaller PPT2Excel.spec --clean
# 输出：dist/PPT2Excel.exe
```

## 发布新版本（触发自动打包）

```bash
git tag v1.0.0
git push origin v1.0.0
```

GitHub Actions 会自动构建 Windows EXE 并创建 Release。

## 项目结构

```
ppt2excel/
├── app.py               # GUI 主程序（PyQt6）
├── excel.py             # 核心转换逻辑
├── PPT2Excel.spec       # PyInstaller 打包配置
├── requirements.txt     # 依赖列表
└── .github/
    └── workflows/
        └── build.yml    # GitHub Actions 自动构建
```

## License

MIT
