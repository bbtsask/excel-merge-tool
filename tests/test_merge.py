"""运行：python -m pytest tests/ 或直接 python tests/test_merge.py"""
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
from merge_tables import merge  # noqa: E402

SAMPLE = Path(__file__).resolve().parent.parent / "sample_data"


def test_merge_sample():
    columns, table, report = merge(SAMPLE, dedupe=True, source_column=True)
    # 三个文件列名取并集 + 来源列
    assert columns == ["日期", "门店", "商品", "数量", "金额", "备注", "来源文件"], columns
    # 3 + 3 + 2 = 8 行，去掉 1 行重复 = 7 行
    assert len(table) == 7, table
    # 空行被跳过并记入报告
    assert any(r["skipped_empty"] == 1 for r in report), report


if __name__ == "__main__":
    test_merge_sample()
    print("OK")
