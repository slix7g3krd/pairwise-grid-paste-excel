# pairwise-grid-paste-excel

## 领域

应用开发

## 主题

Excel 复制粘贴到表格

## 说明

解析按引号转义、重算按批量合并、撤销按整块快照。

## 目录

- `web/__init__.py`
- `web/gridpaste.py`：15 个待实现函数，当前全部抛出 `NotImplementedError`
- `tests/test_gridpaste.py`：15 个参数化用例
- `conftest.py`：把仓库根目录加入 `sys.path`

## 运行

```bash
python -m pytest -q
```

初始状态：15 个用例全部失败。
