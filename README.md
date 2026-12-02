# 净利润口径核查

本次按全库快照重新整理，**整篇目标公司明示归母的报告全部排除**。有利润金额的202篇中，75篇已能说明，127篇仍有口径未明处。[直接看简短结论](全库未明示归母/结论说明.md)。

- [最新Excel](全库未明示归母报告用法_20261202.xlsx)：机构、已确认作者、月份、逐篇结论、未确认项和原文计算。
- [下载完整材料ZIP](https://github.com/lsnnnnnnnn/fin_research_report_check/archive/refs/tags/profit-habits-full-catalog-20261202.zip)：完整解压后，Excel原件链接可离线打开。
- [全库筛选及逐篇数据](全库未明示归母/数据)：包括18,010篇的保留/排除依据及270篇的完整判定。
- [上一批360篇修订说明](历史360篇说明.md)：原文件和提交历史保留。这一批不代表本次仍未确认数量。

范围是截至2026年12月1日15:55:39保存的公司全库快照，12月2日完成本次核查。公司断网不影响已有原件的核对；断网后的新增与修改尚未读取。

重建数据表和简短结论不需要公司网络，也不改变原始判定证据：

```sh
python3 scripts/build_full_library_profit_habits.py
python3 scripts/write_full_library_summary.py
```

Excel由`@oai/artifact-tool`生成；[完成原件链接和筛选](scripts/finish_full_library_workbook.py)后运行：

```sh
python3 scripts/verify_full_library_profit_habits.py
python3 scripts/verify_review_delivery.py
```

第一项核验全库范围、唯一报告数、原件摘要、身份分组、机构和个人的全库分母、月份及Excel全部单元格。第二项同时核验保留的360篇历史交付。
