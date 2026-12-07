# pairwise-excel-multisheet-export

## 领域

应用开发

## 主题

Excel 多工作表导出

## 说明

分表按维度、表名按截断、金额按数值。

## 目录

- `fullstack/__init__.py`
- `fullstack/xlsheet.py`：15 个待实现函数，当前全部抛出 `NotImplementedError`
- `tests/test_xlsheet.py`：15 个参数化用例
- `conftest.py`：把仓库根目录加入 `sys.path`

## 运行

```bash
python -m pytest -q
```

初始状态：15 个用例全部失败。

## 实现说明

`fullstack/xlsheet.py` 已实现，且只依赖 Python 标准库：

- 分表按数据维度（默认“月份”等维度列），三个月数据各成一张工作表；
- 表名按 31 字符上限截断，非法字符替换为全角等价字符，重名自动加 `(n)` 后缀；
- 金额按数值解析（货币符号、千分位、括号负数、百分号），以 `t="n"` 数值单元格
  写入并套用 `#,##0.00`，Excel 中可直接求和；
- 字符按声明编码解码并回退 UTF-8 / GB18030，只剔除 XML 非法控制字符；
- 单表超过 1,048,576 行时自动拆成 `表名 (1/2)`、`表名 (2/2)`；
- 每次导出给出逐表进度与最终“导出完成：N 张表，共 M 行”提示；
- `render_xlsheet` 产出真实 `.xlsx`（zipfile + SpreadsheetML），
  并可用 `load_xlsheet` / `validate_xlsheet` / `replay_xlsheet` 回读校验。

```bash
python -m pytest -q   # 15 passed
```

