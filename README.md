# 净利润原件核查（修订版）

[下载全部修订材料](https://github.com/lsnnnnnnnn/fin_research_report_check/releases/tag/profit-review-corrected-20261202)。完整解压后打开[修订Excel](净利润研报核查_修订版_20261202.xlsx)，表内链接可直接打开原件。

已逐项复核上一版的360份报告，修正7篇报告的16个错值，另停用国瓷材料1194的三个错误量级值。原文明示、计算结果、研究推定和来源冲突分别保存。

- [本次具体更正](本次修订.md)：单位、财年、新旧预测、归属及币种的处理结果。
- [逐篇说明](逐篇说明)：当前结论、候选原数、计算依据与原件页码。
- [完整原件](原件)：原来的360份PDF，内容未改变。
- [结构化结果](数据/逐篇复核结果.json)：金额、原标签、币种、股东层级和逐年限制。

360份是本次复核范围，不代表仍有360份未解决。原143份“归母未定”中，27份补到了本券商直接归母来源；龙旗的预测提供方仍有歧义；32份按计算或普通股口径保存；10份保留研究推断；73份继续保留未知。币种和冲突限制另行检查。

用Python 3核验文件、13项业务回归检查、Excel逐格内容及原件链接：

```sh
python3 scripts/verify_review_delivery.py
```

`apply_verified_review.py`按已核对的证据登记重建本批数据；表格渲染依赖`@oai/artifact-tool`，核验只用Python标准库。[用户提供的复核原稿](复核输入)另存；[完整初版](https://github.com/lsnnnnnnnn/fin_research_report_check/tree/d0302721d2d04444cfe9b33bb11c0deca35c01fd)保留用于追溯。
