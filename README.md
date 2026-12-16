# 表格批量合并工具

把一个文件夹里的多个 Excel / CSV 一键合并成一张表。适合各门店、各部门分别交报表后需要汇总的场景。

## 功能
- 支持 `.xlsx` 和 `.csv` 混排（CSV 自动兼容 UTF-8 / GBK 编码）
- 各文件列名不完全一致时自动取并集，缺的列留空
- 自动去首尾空格、跳过空行
- `--dedupe` 按整行去重
- `--source-column` 标注每行来自哪个文件
- 合并后打印报告：每个文件读了多少行、跳过多少空行

## 用法
```bash
pip install -r requirements.txt
python merge_tables.py 待合并文件夹 -o 合并结果.xlsx --dedupe --source-column
```

`sample_data/` 里有三家门店的示例数据，可以直接拿来试跑。

## 待做（下一步）
- 图形界面（拖文件夹、点按钮），方便卖给不懂命令行的客户
- 打包成 Windows exe，免装 Python
- 按列拆分、按条件筛选等定制功能
