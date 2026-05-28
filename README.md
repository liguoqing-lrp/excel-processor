# Excel 自动化处理工具

一个 Python 命令行工具，用于 Excel/CSV 文件的批量处理。

## 功能

- ✅ **合并文件** — 多个 Excel/CSV 合并为一个
- ✅ **条件筛选** — 按列值筛选数据行
- ✅ **数据统计** — 查看行数、列数、数值分布、缺失值
- ✅ **去重** — 按行或按指定列去重

## 安装

```bash
pip install -r requirements.txt
```

## 使用方法

```bash
# 合并多个 Excel 文件
python excel_tool.py merge data/*.xlsx -o merged.xlsx

# 按条件筛选
python excel_tool.py filter data.xlsx -c "状态" -v "已完成" -o result.xlsx

# 查看数据统计
python excel_tool.py stats data.xlsx

# 去重
python excel_tool.py dedupe data.xlsx -o cleaned.xlsx -c "姓名"
```

## 支持格式

- `.xlsx` / `.xls` — Excel 文件
- `.csv` — CSV 文件

## 许可证

MIT
