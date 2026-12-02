"""Build plain, source-linked reader tables from the frozen research outputs."""
import argparse
import csv
import gzip
import json
import hashlib
import re
from collections import defaultdict
from pathlib import Path


def read(path, sep=','):
    with (gzip.open if path.suffix=='.gz' else open)(path,'rt',encoding='utf-8-sig',newline='')as f:
        return list(csv.DictReader(f,delimiter=sep))


def readable(text):
    text=re.sub(r'(?<![A-Za-z])PL(?![A-Za-z])','利润表',text)
    text=re.sub(r'(?<![A-Za-z])CF(?![A-Za-z])','现金流量表',text)
    return text.replace('本期普通归母','本期归母').replace('年度普通归母','年度归母')


def main(a):
    catalog=read(a.catalog,'\t');pool=read(a.pool);ready=read(a.inputs)
    available=read(a.availability);restrictions=read(a.restrictions)
    statuses={r['报告ID']:r for r in read(a.status)} if a.status else {}
    accepted=defaultdict(list);sources=defaultdict(list);limits=defaultdict(list);names=defaultdict(set)
    for r in ready:accepted[r['report_id']].append(r)
    for r in pool:sources[r['report_id']].append(r)
    for r in restrictions:limits[r['report_id']].append(r.get('exclusion_reason',''))
    for r in available:
        if r.get('selected_parent_available','').lower()in('false','0'):
            limits[r['report_id']].append(r['fiscal_year']+'年：'+r.get('limitation','尚未取得可用归母'))
    for r in read(a.byline,'\t'):
        if r['author_role']in('analyst','author'):names[r['report_id']].add(r['author_name'])
    currency_names={'CNY':'人民币','USD':'美元','HKD':'港元'}
    def display_currency(r):
        if r.get('currency_policy')=='research_default_domestic_CNY':return '人民币（研究默认）'
        return currency_names.get(r.get('currency',''),r.get('currency')or'原文未明示')
    def forecasts(rows):
        return '\n'.join(r['fiscal_year']+'：'+r['printed_amount']+r['unit']+'，'+display_currency(r)for r in sorted(rows,key=lambda r:(r['fiscal_year'],r.get('currency',''))))
    def assumptions(r):
        yes=lambda key:str(r.get(key,'')).lower()in('true','1','是')
        notes=[]
        if int(r['fiscal_year'])<a.target_year:notes.append('财年早于本次截面目标；只保留原数，不参与本次一致预期')
        if r.get('currency_policy')=='research_default_domestic_CNY':notes.append('原文省略币种，研究按人民币计算')
        if yes('currency_source_conflict'):notes.append('同篇币种标题矛盾；严格原文对照排除此篇')
        if yes('research_parent_inference'):notes.append('股东归属由同篇证据推定；严格原文对照排除此项')
        if yes('unit_research_inference'):
            notes.append('金额单位按同篇数值关系推定；严格原文对照排除此项')
        if yes('source_selection_research_inference') and not yes('currency_source_conflict'):
            notes.append('按固定来源顺序取值；严格原文对照排除此项')
        return '；'.join(notes)
    def basis(r):
        if str(r.get('source_selection_research_inference','')).lower()in('true','1','是'):
            return '另一处候选尚未唯一对应；按固定来源顺序取值，对照数据排除此项'
        if str(r.get('research_parent_inference','')).lower()in('true','1','是'):
            if '上下文' in r.get('source_kind','') or re.search(r'归母.*(?:增速|同比)',r.get('research_assumptions','')):
                return readable(r.get('research_assumptions','').split('|')[0])
            return '采用已有归属解释，仍作为归母推定保留，对照数据排除此项'
        if '正文'in r.get('source_layer','') or '正文'in r.get('source_role',''):
            return '正文明确列出年度归母预测及金额单位'
        if r.get('source_layer')=='当前发布字段':
            return '采用库内有原格校验的明确归母字段，原页位置保留'
        return '原件'+(r.get('source_role')or'表格')+'明示归母，按对应年度取值'
    report_rows=[]
    excluded_rows=[];ownership_limits=[]
    for r in catalog:
        rid=r['report_id'];rows=accepted[rid]
        status='已取年度归母预测'if rows else'已找到归母；使用条件受限'if sources[rid]else'尚未取得符合研究规则的年度归母预测'
        checked=statuses.get(rid,{})
        reason=readable(checked.get('原文具体原因',''))
        treatment=readable(checked.get('处理办法',''))
        if checked.get('处理状态'):status=checked['处理状态']
        if not rows:
            unresolved=[rid,r['stock_name'],r['org'],r['report_date'],status,
                reason,checked.get('原文要点',''),treatment,a.pdf_prefix+'/'+rid+'.pdf']
            excluded_rows.append(unresolved)
            if '归属' in status and ('裸名' in status or '股东称法' in status):
                ownership_limits.append(unresolved)
        notes=list(limits[rid])
        if reason:notes=[reason,treatment]+notes
        notes += [assumptions(x) for x in rows if assumptions(x)]
        report_rows.append([rid,r['stock_name'],r['org'],'、'.join(sorted(names[rid])),r['report_date'],status,
            forecasts(rows or sources[rid]),'\n'.join(x for x in dict.fromkeys(notes) if x),a.pdf_prefix+'/'+rid+'.pdf'])
    details=[]
    for r in ready:
        details.append([r['company_name'],r['company_code'],r['broker'],r['report_date'],r['report_id'],r['fiscal_year'],r['printed_amount'],r['unit'],
            display_currency(r),r['source_page'],r['source_label'],basis(r),assumptions(r),a.pdf_prefix+'/'+r['report_id']+'.pdf'])
    tables=[{'name':'全库逐篇取数','headers':['报告ID','公司','券商','当前可见署名','报告日期','处理结果','年度归母预测原数','使用限制','原件入口'],'rows':report_rows},
            {'name':'年度归母原数','headers':['公司','证券代码','券商','报告日期','报告ID','财年','采用原数','原单位','币种','原件页码','来源科目标签','采用依据','研究假设及使用限制','原件入口'],'rows':details},
            {'name':'未入主样本原因','headers':['报告ID','公司','券商','报告日期','处理结果','原文具体原因','原文要点','处理办法','原件入口'],'rows':excluded_rows}]
    if ownership_limits:tables.append({'name':'仍缺股东归属依据','headers':['报告ID','公司','券商','报告日期','处理结果','原文具体原因','原文要点','处理办法','原件入口'],'rows':ownership_limits})
    choices=[]
    if a.source_choices:
        for r in read(a.source_choices):
            evidence=json.loads(r['evidence_json'])
            alternatives=evidence.get('alternatives',[])
            selected=next((x for x in sources[r['report_id']] if x['fiscal_year']==r['fiscal_year'] and x.get('currency','')==r.get('currency','')),None)
            def show(x):
                return '第'+str(x.get('physical_page',''))+'页：'+str(x.get('amount',''))+str(x.get('printed_unit',''))
            chosen=('第'+selected['source_page']+'页：'+selected['printed_amount']+selected['unit'])if selected else''
            choices.append([r['report_id'],catalog_by_id(catalog,r['report_id'])['stock_name'],r['fiscal_year'],
                '原数存在差异，按固定顺序取值',chosen,'\n'.join(show(x)for x in alternatives),
                evidence.get('why_not_unique_fact',''),evidence.get('strict_policy',''),a.pdf_prefix+'/'+r['report_id']+'.pdf'])
    if a.conflict_resolutions:
        for r in read(a.conflict_resolutions):
            if r.get('decision')!='exclude_genuine_original_conflict':continue
            choices.append([r['report_id'],catalog_by_id(catalog,r['report_id'])['stock_name'],r['fiscal_year'],
                '同口径原文冲突，排除此报告年度','不取值',r.get('evidence_text',''),r.get('reason',''),
                '本报告年度不使用；同机构有更新的可用预测时另按时间规则判断',a.pdf_prefix+'/'+r['report_id']+'.pdf'])
    if a.currency_conflicts:
        for r in read(a.currency_conflicts):
            choices.append([r['report_id'],r['company_name'],r['fiscal_years'],'同一组原数的币种标题冲突',
                '第'+r['summary_physical_page']+'页原印百万元，币种按研究假设处理',
                '第'+r['PL_physical_page']+'页同组原数却印百万美元：'+r['same_printed_amounts'],
                r.get('recommended_conservative_treatment',''),'严格原文及币种对照排除此篇',a.pdf_prefix+'/'+r['report_id']+'.pdf'])
    if choices:tables.append({'name':'取舍与原文冲突','headers':['报告ID','公司','财年','问题','采用值','其他原数','判定依据','处理办法','原件入口'],'rows':choices})
    if a.derivation_evidence:
        derivations=[]
        def expand(statement):return statement.replace('FY','').replace('PL','利润表').replace('CF','现金流量表')
        for r in read(a.derivation_evidence):
            literal=str(r['同篇已另有字面归母']).lower()in('true','1','是')
            derivations.append([r['报告ID'],r['公司'],r['机构'],expand(r['绝对财年']),r['研究层级'],
                expand(r['税后总额计算']),expand(r['股东归属研究关系式']),expand(r['为何只作研究假设']),
                '采用同篇明确归母，本推定不另计票' if literal else '工作样本采用现金流量表原印起算值；严格原文对照排除',
                a.pdf_prefix+'/'+r['报告ID']+'.pdf'])
        tables.append({'name':'报表关系推定','headers':['报告ID','公司','券商','财年','推定类型','税后总额计算','股东归属研究关系式','推定的限制','采用办法','原件入口'],'rows':derivations})
    if a.growth_evidence:
        growth=[]
        for r in read(a.growth_evidence):
            growth.append([r['报告ID'],r['公司'],r['券商'],r['预测年'],r['原标签'],r['上年原印金额'],r['本年原印金额'],
                r['原单位'],r['正文归母同比'],readable(r['具体连接说明']),readable(r['其他序列比较']),r['处理'],
                a.pdf_prefix+'/'+r['报告ID']+'.pdf'])
        tables.append({'name':'归母增速连接','headers':['报告ID','公司','券商','财年','原标签','上年原数','本年原数','原单位','正文归母同比',
            '连接依据','其他原文序列比较','采用办法','原件入口'],'rows':growth})
    # Original PDF prose may contain non-printing font separators, illegal in
    # XML 1.0. Keep the original evidence untouched and only clean reader text.
    controls=re.compile(r'[\x00-\x08\x0b\x0c\x0e-\x1f]')
    protected={'报告ID','证券代码','报告日期','财年','采用原数','原单位','币种','原件页码','原件入口'}
    cleaned=[]
    for table in tables:
        for number,row in enumerate(table['rows'],2):
            for col,value in enumerate(row):
                if not isinstance(value,str)or not controls.search(value):continue
                if table['headers'][col]in protected:raise ValueError('Control character in a financial value or identifier')
                new=controls.sub(' ',value)
                cleaned.append({'sheet':table['name'],'row':number,'column':table['headers'][col],
                    'original_text_sha256':hashlib.sha256(value.encode()).hexdigest(),
                    'display_text_sha256':hashlib.sha256(new.encode()).hexdigest(),
                    'replaced_codepoints':[ord(c)for c in controls.findall(value)]})
                row[col]=new
    a.out.parent.mkdir(parents=True,exist_ok=True)
    a.out.write_text(json.dumps(tables,ensure_ascii=False))
    a.out.with_name(a.out.stem+'_xml_text_cleaning.json').write_text(json.dumps({'original_evidence_unchanged':True,'reader_cells_cleaned':cleaned},ensure_ascii=False,indent=2)+'\n')
    print(json.dumps({'catalog_reports':len(catalog),'distinct_report_rows':len({r[0]for r in report_rows}),'research_forecasts':len(details),'tables_json':str(a.out)},ensure_ascii=False))


def catalog_by_id(catalog, rid):
    return next(r for r in catalog if r['report_id']==rid)


if __name__=='__main__':
    p=argparse.ArgumentParser(description=__doc__)
    for n in ['catalog','byline','pool','inputs','availability','restrictions','out']:p.add_argument('--'+n,type=Path,required=True)
    p.add_argument('--pdf-prefix',default='../profit_original_census_20261201/全部原件')
    p.add_argument('--target-year',type=int,default=2026)
    for n in ['status','source-choices','conflict-resolutions','currency-conflicts','derivation-evidence','growth-evidence']:p.add_argument('--'+n,type=Path)
    main(p.parse_args())
