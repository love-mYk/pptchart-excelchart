# PPT2Excel — PPT 图表数据提取工具

将 PowerPoint 中的图表数据一键提取为可编辑的 Excel 文件。

![Build](https://github.com/YOUR_USERNAME/ppt2excel/actions/workflows/build.yml/badge.svg)

这个工具， 主要是解决一些ppt表格原始数据的痛点。 
我们拿到了ppt 对里面数据想提取出来，通常这些表格都不是内嵌的。 无法获得原始数据。
但是ppt 自身是存储了 这些数据的信息的， 其实你解压缩就能看到， 但是是用xml写成的。 ppt 自身去解析和渲染， 然后出来的charts
这个程序就像一个逆向工程， 从xml这些结构化的 文字里， 解析出原始的数据。 在和charts 做好匹配。 
这样你对原始数据可以说就一定程度上掌握和获取的。

但是程序还是有一些bug， 不同图标兼容的不是很好， 有时候一个系列， 数据的选择它 肯能会少一行。
不知道为什么， 我也试着去修正了， 但是没搞定。尝试vibecoding 去改， 也没成功。
但是不影响使用， 使用者， 稍微调整小就能完整使用。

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
