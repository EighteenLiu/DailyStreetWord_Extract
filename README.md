# DOC/DOCX 日报内容提取与汇总表生成程序

用于批量读取生活垃圾分类检查日报 `.doc/.docx`，提取检查日期、街道、点位名称和存在问题，并按模板生成动态扩展的 Excel 汇总表。

## 图形界面运行

```powershell
python gui.py
```

界面支持：

- 选择日报文件夹地址
- 读取该文件夹下所有 `.doc/.docx/.pdf` 日报
- 选择 Excel 模板文件
- 选择输出 `.xlsx` 地址
- 设置默认街道、工作表名称、是否递归读取子文件夹
- `.doc` 默认调用 Windows Microsoft Word 自动转换为 `.docx`，再用 `python-docx` 解析
- 运行后在界面显示处理结果，并在 `logs` 目录生成日志

## 命令行运行

```powershell
python main.py --input ./input --template ./template/点位提取汇总_模板.xlsx --output ./output/点位提取汇总表.xlsx --default-street 椿树街道
```

`.docx` 和 `.pdf` 文件可直接解析。`.doc` 文件不能用 `python-docx` 直接解析，程序提供三种 DOC 模式：

- `word`：每次调用 Windows Microsoft Word 转 `.docx`，最准确但慢。
- `pdf`：优先读取同目录同名 PDF，最快；没有同名 PDF 时会读取缓存，没有缓存再用 Word 转换。
- `auto`：优先读取缓存 `.docx`；没有缓存或源 `.doc` 已更新时，调用 Word 转换并写入缓存。

```powershell
python main.py --input ./input --recursive --template ./template/点位提取汇总_模板.xlsx --output ./output/点位提取汇总表.xlsx --doc-mode auto
```

使用 `.doc` 解析需要：

- Windows 已安装 Microsoft Word
- Python 环境安装 `pywin32`

## 输出

- `output/*.xlsx`：汇总表，包含三层动态表头。
- `logs/run_*.log`：运行日志。
- `logs/warnings_*.log`：推断日期、街道等警告。
- `logs/review_*.csv`：需要人工复核的文件清单。

## 测试

```powershell
pytest
```
