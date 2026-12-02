#!/usr/bin/env python3
"""Write a short reader-facing explanation from the checked delivery tables."""
import json
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
DATA = ROOT / '全库未明示归母/数据'


def main():
    s = json.loads((DATA / '结论汇总.json').read_text())
    unresolved = s['unresolved_reports']
    broker_counts = '\n'.join(f'| {name} | {count} |' for name, count in s['unresolved_by_broker'].items())
    text = f'''按你确认的规则，整篇只要对目标公司明示归母，就不再列入这张表。判断覆盖历史、季度、预测和图表；同业公司的归母数字不触发排除。

在截至2026年12月1日保存的全库快照中，270篇没有这种明示。其中{s['with_profit_amount_reports']}篇列有需要解释的利润金额，{s['explained_reports']}篇已能说明，**{unresolved}篇仍有利润类别或股东层级未写清**。另{s['no_profit_amount_reports']}篇只列EPS、比例、无点值图、经营信息，或只有其他主体的利润金额，单独保存，不计入未知。这里按报告计数，同一篇有多个年份、多个问题或多个作者，均只算一篇。

现有证据支持的规律是：不能给某家机构或某个人设置一个通用的“净利润恒等于归母”规则。报告中使用哪一种利润，与表格位置和是否调整有关。

国投证券的三未信安117、鼎捷数智229和润泽科技12982668都有赵阳、夏瀛韬参与。利润表使用扣除少数股东损益后的利润，现金流量表的同名“净利润”却使用扣除前的合并税后额。例如三未信安2026年现金流表22.1减去少数股东损益2.2，得到利润表19.9百万元。键邦股份285等报告的现金流表又沿用分摊后的数，因此连同机构的现金流表也不能一概而论。[三未信安第3页](../原件/03_归属推定/三未信安_国投证券_117.pdf#page=3)。实际原件路径以Excel为准。

瑞银证券王佳怡在2026年6月15日至8月26日的14篇已确认参与报告都写“净利润(UBS)”，其中7篇正文又直接写“净利润”。摩根大通穆磊在5月27日至11月23日的16篇已确认参与报告都列调整后净利润，其中8篇另裸称净利润。这说明同一作者参与的多篇报告反复使用这些写法，但品牌标签和“调整后”本身都不能证明股东归属。联合署名只能说明参与了报告，不能据此认定是谁独立制定了口径。

高盛北新建材5511538的现金流表把税前额放在“Net Profit”行。例如2026年利润表净利润2364、所得税250、少数损益99，合计2713百万元，与现金流表2712相差1百万元，差额落在各项按整数打印可能产生的舍入范围内。历史和预测各年关系相同，不能把这个行名当作标准归母净利润。摩根大通常熟银行210、416122、8602365可说明为少数损益分摊后的调整利润，但历史调整桥仍缺171/174百万元。这三篇不再算股东归属未知，也不能把调整后金额直接当标准归母使用。

仍未确认的{unresolved}篇按机构列在下面。已识别为UBS、ModelWare或调整后口径，但尚不能确定是否扣少数股东的，也在这里；它们的具体缺口已逐篇写出。缺币种、缺年度预测和未公开调整桥不会单独扩大这个数量。第三方市场共识只是对照，不计作本分析师预测；其供应商原字段未核的情况另行标明，也不扩大自家口径未知。

| 机构 | 仍未确认的报告篇数 |
| --- | ---: |
{broker_counts}

Excel先看“机构用法”和“已确认作者用法”，可以看到写法、出现位置、首末报告日和月份。分母取全库该机构或该已确认作者的报告，不是只拿筛剩的报告算比例。同名未证实同人的，放在“署名未连接身份”逐篇列出。最早到最晚只表示这些日期确实出现过，不表示期间每篇都这样写；12月数据只到12月1日。

需要看具体问题时，打开“仍未确认”，按机构或署名筛选，再到“原文与计算”查同一个报告ID。每行都有原句、数值或数列、期间、物理页码和原件入口。“逐篇结论”同时保留能解释的例子，方便对照。跨篇补证只适用于列出的公司、期间和利润行；它是12月2日的事后核对，不能在历史回测中假称当时已经知道后续证据。
'''
    # Link actual delivered paths, not a guessed Chinese company filename.
    index = json.loads((DATA / '原件索引.json').read_text())
    guessed = '../原件/03_归属推定/三未信安_国投证券_117.pdf#page=3'
    text = text.replace(guessed, '../' + index['117']['path'] + '#page=3')
    text = text.replace('。实际原件路径以Excel为准。', '。')
    (ROOT / '全库未明示归母/结论说明.md').write_text(text)
    (ROOT / 'README.md').write_text(f'''# 净利润口径核查

本次按全库快照重新整理，**整篇目标公司明示归母的报告全部排除**。有利润金额的{s['with_profit_amount_reports']}篇中，{s['explained_reports']}篇已能说明，{unresolved}篇仍有口径未明处。[直接看简短结论](全库未明示归母/结论说明.md)。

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
''')


if __name__ == '__main__':
    main()
