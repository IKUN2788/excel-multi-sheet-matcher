# 多Sheet匹配器

基于 PyQt5 的 Excel 多 Sheet 横向匹配工具，支持 A 表单列匹配 B 表多列，结果按规则分 Sheet 导出。

## 功能特性

- **拖拽/点击加载**：支持 `.xlsx` / `.xls` 文件拖拽或对话框选择
- **多 Sheet 支持**：自动识别文件内所有 Sheet，可跨 Sheet 配置匹配规则
- **灵活匹配规则**：
  - A 表选 1 个 Sheet 的 1 列作为 Key
  - B 表选 1 个 Sheet 的 Key 列 + 多个输出列
  - 支持添加多条规则，每条规则独立产生结果
- **匹配选项**：精确匹配、区分大小写
- **结果展示**：每条规则一个 Tab 页，显示匹配统计
- **一键导出**：所有规则结果导出到同一个 Excel 文件，每条规则一个 Sheet

## 安装依赖

```bash
pip install PyQt5 pandas openpyxl
```

## 使用方法

```bash
python excel_matcher_a_to_multi_b.py
```

1. 拖入或选择 **表A** 和 **表B** 文件
2. 点击「添加匹配规则」，选择左 Sheet/Key 列、右 Sheet/Key 列/输出列
3. 点击「开始匹配」查看结果
4. 点击「导出结果」保存为 Excel

## 匹配逻辑

- 使用 `pandas.merge` 左连接（`how='left'`）
- B 表输出列自动加 `B_` 前缀避免列名冲突
- 匹配前自动去除 Key 列首尾空格
