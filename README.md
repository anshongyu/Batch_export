# Speos XMP 批量导出工具（中文说明）

本工具用于在 Windows 下批量读取 Speos `.xmp` 结果文件，并导出为 `.png` 图片；可选导出测量值为 `.txt`。

## 1. 功能概览

- 支持两种模式：`Photometric Lab`、`HumanVision Lab`
- 批量扫描输入目录下全部 `.xmp`
- 可选按文件名关键字筛选待处理文件
- 支持同名输出自动追加序号（如 `_1`、`_2`），避免跳过
- 可选调用 COM 的 `MeasuresExportTXT` 导出测量值
- 支持导入 XML 模板

## 2. 部署方法（开发/运行环境）

### 2.1 环境要求

- 操作系统：Windows
- Python：`3.12+`
- 已安装并注册 Speos Labs / Viewer 的 COM 组件

项目依赖（见 `pyproject.toml`）：

- `pyside6>=6.11.1`
- `pywin32>=312`

### 2.2 获取代码

将项目放到本地目录，例如：

```powershell
C:\Py_Projects\Batch_export
```

### 2.3 创建并激活虚拟环境（PowerShell）

```powershell
cd C:\Py_Projects\Batch_export
python -m venv .venv
Set-ExecutionPolicy -Scope Process -ExecutionPolicy RemoteSigned
.\.venv\Scripts\Activate.ps1
```

### 2.4 安装依赖

方式 A（推荐，使用 uv）：

```powershell
uv sync
```

方式 B（使用 pip）：

```powershell
pip install -e .
```

## 3. 使用说明

### 3.1 启动程序

```powershell
python .\main.py
```

### 3.2 界面配置说明

1. `Lab Mode`
	- 选择 `Photometric Lab` 或 `HumanVision Lab`
2. `Input Folder`
	- 待处理 `.xmp` 文件目录（会递归扫描）
3. `Output Folder`
	- 导出 `.png` / `.txt` 的输出目录
4. `XML Template`（可选）
	- 模板格式 `.xml` 文件
	- 程序会优先调用：`ImportTemplate(xml, 1, 1, 1)` 会按照模板进行显示设置
	- 参数含义：`bDisplayOptions=1`、`bMeasures=1`、`bAreasToMap=1`
5. `Filename Keyword`（可选）
	- 例如有多个探测器(亮度，强度)结果，可以用关键字过滤
6. `ProgID Candidates`
	- COM ProgID 候选列表，使用英文分号 `;` 分隔 不需要更改
7. 图像选项
	- `Overwrite existing outputs (PNG/TXT)`：覆盖同名输出
	- `Export measures TXT (MeasuresExportTXT)`：额外导出测量值 `.txt`
	- `Use SetColorMode (Photometric only)`：仅 Photometric 模式可用
	- `Colormode`：色图模式 如果使用template模板会覆盖这个选项

### 3.3 运行流程建议

1. 先点 `Check COM` 检查是否能连接 Viewer COM
2. 确认参数后点 `Start`
3. 在日志区查看每个文件处理结果
4. 如需中止，点 `Stop`

### 3.4 输出命名规则

- 默认输出名：`<xmp_stem>.png` 和 `<xmp_stem>.txt`
- 若关闭覆盖且存在同名文件，不会跳过：
  - 自动改为 `<xmp_stem>_1.*`、`<xmp_stem>_2.*`，依次递增

## 4. 打包方法

本项目可用 PyInstaller 打包为可执行文件。

### 4.1 方式 A：命令行 onefile 打包

在项目根目录执行：

```powershell
uv run pyinstaller --onefile main.py
```

或使用已激活 venv：

```powershell
pyinstaller --onefile main.py
```

产物默认在：

```text
dist\main.exe
```

### 4.2 方式 B：按 spec 文件打包

项目已包含 `main.spec`，可执行：

```powershell
pyinstaller .\main.spec
```

说明：

- 该 spec 当前配置 `console=True`，会带控制台窗口
- 如需纯 GUI（无控制台），可将 `main.spec` 里的 `console=True` 改为 `console=False` 后重打包

### 4.3 打包后部署建议

- 将 `dist\main.exe` 分发到目标 Windows 机器
- 目标机器必须已安装并注册 Speos Viewer/Lab COM 组件
- 首次运行建议先点击 `Check COM` 验证环境

## 5. 常见问题

### 5.1 无法连接 COM

现象：`Unable to connect COM object`

排查：

- 确认已安装对应 Speos Viewer/Lab
- 检查 COM 注册是否正常
- 在界面中调整 `ProgID Candidates` 顺序和内容


## 6. 目录示例

```text
Batch_export/
  main.py
  main.spec
  pyproject.toml
  README.md
  README_zh.md
```

