"""Build a focused, portable review package for the reported 321 + 39 reports.

Read-only against the research inputs. The package includes every original PDF,
per-report notes, selected evidence and a plain workbook with relative PDF links.
"""
import argparse
import csv
import gzip
import hashlib
import json
import re
import shutil
import subprocess
import sys
import zipfile
from collections import Counter,defaultdict
from pathlib import Path
import xml.etree.ElementTree as ET

from build_parent_delivery_tables import readable


GROUPS={
 'unit':('01_单位推定',10,'已有暂用值，单位仍靠推定','看原表单位和同年正文，确认金额应按元、万元、百万元还是亿元读取。'),
 'choice':('02_来源取舍',41,'已有暂用值，来源尚未唯一确定','并排看所列各页，确认哪处是本次预测，另一处为何不同。'),
 'parent':('03_归属推定',124,'已有暂用值，归属仍靠推定','核对归母说明、年度增速或利润拆分，是否对应当前暂用的年度数。'),
 'conflict':('04_原文冲突',3,'没有采用值，两处同口径数矛盾','对照两处同年归母金额，找明确的更新或更正依据。'),
 'owner':('05_归母未定',143,'没有采用值，归母金额未取定','看所列净利润原页及同篇说明，确认年度归母金额或可核的分摊关系。'),
 'currency':('附录_币种受限',38,'已有利润金额，币种未定而暂不入样本','看预测行及同一财务表的币种说明；这里需要确认币种，不是补汇率。'),
 'code':('附录_证券映射',1,'已有利润金额，公司代码尚未对应','核对首页公司名称和主体标识，确认数据库映射；不要直接拿供应商编号当交易代码。'),
}
FLAGS={'parent':'research_parent_inference','choice':'source_selection_research_inference','unit':'unit_research_inference'}
PAGE_KEYS={'physical_page','物理页','页码','source_page','original_page','physical_pages','pages','物理页码','year_header_physical_page','归母同比物理页','金额物理页'}
BAD_XML=re.compile(r'[\x00-\x08\x0b\x0c\x0e-\x1f]')


def read(path,sep=','):
 with(gzip.open if path.suffix=='.gz'else open)(path,'rt',encoding='utf-8-sig',newline='')as f:return list(csv.DictReader(f,delimiter=sep))
def yes(value):return str(value).lower()in('true','1','是')
def sha(path):return hashlib.sha256(path.read_bytes()).hexdigest()
def parse(text):
 try:return json.loads(text)if isinstance(text,str)and text[:1]in'{['else text
 except(ValueError,TypeError):return text
def walk(value,depth=0):
 if depth>12:return
 value=parse(value)
 if isinstance(value,dict):
  yield value
  for x in value.values():yield from walk(x,depth+1)
 elif isinstance(value,list):
  for x in value:yield from walk(x,depth+1)
def pages(value):
 found=set()
 for row in walk(value):
  for key,v in row.items():
   if key not in PAGE_KEYS:continue
   if isinstance(v,(str,int,float)):found.update(int(x)for x in re.findall(r'\d+',str(v)))
   elif isinstance(v,list):
    for x in v:
     if isinstance(x,(str,int,float)):found.update(int(n)for n in re.findall(r'\d+',str(x)))
 return found
def original_rows(value):
 result=[];seen=set()
 for q in walk(value):
  if not q.get('physical_page')or 'printed_amount'not in q:continue
  line=f"第{q['physical_page']}页，{q.get('period','')}，{q.get('original_label')or q.get('raw_label')or''}：{q['printed_amount']}{q.get('printed_unit')or'（原行单位未标）'}"
  if line not in seen:result.append(line);seen.add(line)
 return result
def safe_name(value):return re.sub(r'[\\/:*?"<>|#\x00-\x1f]','_',value or'未列名')[:24]
def write_csv(path,rows):
 if not rows:return
 fields=list(dict.fromkeys(k for r in rows for k in r))
 with(gzip.open if path.suffix=='.gz'else open)(path,'wt',encoding='utf-8-sig',newline='')as f:
  w=csv.DictWriter(f,fields);w.writeheader();w.writerows(rows)
def point(r):return f"{r['fiscal_year']}年：第{r['source_page']}页“{r['source_label']}”{r['printed_amount']}{r['unit']}"


def prepare(a):
 d=a.data;b=a.base;out=a.out;out.mkdir(parents=True,exist_ok=True);data=out/'数据';data.mkdir(exist_ok=True)
 prior_path=data/'范围与原件核验.json'
 prior_files=json.loads(prior_path.read_text()).get('original_PDFs',[])if prior_path.exists()else[]
 status={r['报告ID']:r for r in read(d/'report_status/全库逐报告处理状态.csv.gz')}
 ready=read(d/'prepared_inputs/归母预测研究输入.csv.gz');pool=read(d/'identity_source_audit/final_pool/selected_parent_pool.csv.gz')
 groups={k:{r['report_id']for r in ready if yes(r.get(flag))}for k,flag in FLAGS.items()}
 groups['owner']={rid for rid,r in status.items()if int(r['已有可取归母报告年数'])==0 and '归属'in r['处理状态']and('裸名'in r['处理状态']or'股东称法'in r['处理状态'])}
 groups['conflict']={rid for rid,r in status.items()if r['处理状态']=='原文同口径归母确有冲突'}
 groups['currency']={rid for rid,r in status.items()if r['处理状态']=='归母金额已取得，仅有币种或单位使用限制'}
 groups['code']={rid for rid,r in status.items()if r['处理状态']=='归母金额已取得，证券或机构等必要标识未闭合'}
 assigned={}
 for group,ids in groups.items():
  assert len(ids)==GROUPS[group][1],(group,len(ids))
  for rid in ids:
   assert rid not in assigned,('overlap',rid);assigned[rid]=group
 ids=set(assigned);main_ids=ids-groups['currency']-groups['code'];assert len(main_ids)==321 and len(ids)==360
 catalog={r['report_id']:r for r in read(b/'db/current_reports.tsv','\t')}
 for c in catalog.values():
  if c.get('stock_name','').strip().lower()in('','null','none','nan'):
   c['stock_name']=re.split(r'[-－]',c['title'],maxsplit=1)[0]+'（标题名称）'
 byline=defaultdict(set)
 for r in read(b/'db/byline_rows.tsv','\t'):
  if r['report_id']in ids and r['author_role']in('analyst','author'):byline[r['report_id']].add(r['author_name'])
 selected=defaultdict(list);flagged=defaultdict(list)
 for r in pool:
  if r['report_id']in ids:selected[r['report_id']].append(r)
 for r in ready:
  if r['report_id']in ids and any(yes(r.get(f))for f in FLAGS.values()):flagged[r['report_id']].append(r)
 legacy={r['candidate_id']:r for r in read(d/'identity_source_audit/accepted_bare_parent_candidates.csv.gz')}
 repairs={r['candidate_id']:r for r in read(d/'root_source_repairs_final/parent_source_repairs.csv.gz')}
 choices={(r['report_id'],r['fiscal_year'],r['currency']):r for r in read(d/'identity_source_audit/final_pool/source_choice_inconsistencies.csv.gz')}
 hard=defaultdict(list)
 for r in read(d/'bridges/conflict_closeout/conflict_resolutions.csv.gz'):
  if r['report_id']in groups['conflict']:hard[r['report_id']].append(r)
 bare=defaultdict(list)
 for r in read(b/'results/全库年度裸名净利润解释.csv.gz'):
  if r['报告ID']in ids:bare[r['报告ID']].append(r)
 manifest={r['报告ID']:r for r in read(b/'全库MinIO原件清单.csv.gz')}
 pdf_links={};pdf_audit=[]
 for rid in sorted(ids,key=int):
  c=catalog[rid];folder=GROUPS[assigned[rid]][0]
  rel=Path('原件')/folder/(safe_name(c['stock_name'])+'_'+safe_name(c['org'])+'_'+rid+'.pdf')
  src=a.originals/(rid+'.pdf');dest=out/rel;dest.parent.mkdir(parents=True,exist_ok=True)
  expected=manifest[rid]['实际原件摘要'];assert sha(src)==expected,(rid,'source pdf SHA')
  if not dest.exists():shutil.copy2(src,dest)
  assert sha(dest)==expected,(rid,'copied pdf SHA')
  pdf_links[rid]=rel.as_posix();pdf_audit.append({'report_id':rid,'group':assigned[rid],'file':rel.as_posix(),'sha256':expected,'bytes':dest.stat().st_size})
 expected_files={r['file']for r in pdf_audit}
 for old in prior_files:
  old_path=out/old['file']
  if old['file']not in expected_files and old_path.exists():
   assert sha(old_path)==old['sha256'],'A previously generated PDF was edited; keep it separately before rebuilding'
   old_path.unlink()
 print(json.dumps({'PDF_reports_copied_and_SHA_verified':len(pdf_audit),'main_321':len(main_ids),'appendix_39':39},ensure_ascii=False),flush=True)
 evidence={};explanations={};page_map={};detail_rows=[];legacy_matched=0;unit_matched=0
 for rid in sorted(ids,key=int):
  group=assigned[rid];s=status[rid]
  e={'report_id':rid,'category':group,'status':s,'selected_sources':selected[rid],'flagged_research_inputs':flagged[rid],
     'original_bare_profit_records':bare[rid],'hard_conflicts':hard[rid],'legacy_source_records':[],'unit_repairs':[],'source_choices':[]}
  texts=[]
  for r in sorted(flagged[rid],key=lambda x:(x['fiscal_year'],x.get('currency',''))):
   proof=[];label=GROUPS[group][0].split('_',1)[1]
   if group=='parent':
    old=legacy.get(r['chosen_candidate_id'])
    if old:
     q=parse(old['source_record_json']);e['legacy_source_records'].append(old);legacy_matched+=1
     proof.append('既有解释（仍作研究推定）：'+readable(q.get('核对说明')or q.get('归属依据')or''))
    else:proof.append(readable(r.get('research_assumptions','').split('|')[0]))
   elif group=='unit':
    repair=repairs.get(r['chosen_candidate_id']);assert repair,(rid,r['chosen_candidate_id'],'unit evidence')
    e['unit_repairs'].append(repair);unit_matched+=1
    proof.append('当前按'+r['unit']+'读取；本表单位未直接闭合，依据同篇其他页的对应数推定。')
    proof.extend(original_rows([repair.get('bindings_json',''),repair.get('evidence_json','')]))
   elif group=='choice':
    choice=choices.get((rid,r['fiscal_year'],r.get('currency_fact','')))
    if not choice:choice=choices.get((rid,r['fiscal_year'],r.get('currency','')))
    assert choice,(rid,r['fiscal_year'],'choice evidence')
    e['source_choices'].append(choice);q=parse(choice['evidence_json'])
    proof.append('当前暂用：'+point(r))
    for alt in q.get('alternatives',[]):proof.append(f"原件另处：第{alt.get('physical_page','')}页，{alt.get('role','')}，{alt.get('amount','')}{alt.get('printed_unit','')}（{alt.get('currency')or'该处币种未标'}）")
    proof.append(readable(q.get('why_not_unique_fact')or q.get('policy')or''))
    if yes(r.get('currency_source_conflict')):proof.append('本篇还存在百万元与百万美元标题矛盾，不能把它当成已核实的双币换算。')
   detail='\n'.join(dict.fromkeys(x for x in proof if x));texts.append(r['fiscal_year']+'年：'+detail)
   currency=r.get('currency_fact')or('原文未明示；研究按人民币'if r.get('currency_policy')=='research_default_domestic_CNY'else'原文未明示')
   detail_rows.append([rid,catalog[rid]['stock_name'],catalog[rid]['org'],catalog[rid]['report_date'],label,r['fiscal_year'],r['printed_amount'],r['unit'],currency,
       r['source_label'],r['source_page'],detail,GROUPS[group][3],pdf_links[rid]])
  if not texts:
   texts.append(readable(s['原文具体原因']))
   for r in hard[rid]:texts.extend([readable(r.get('reason','')),r.get('evidence_text','')])
  explanations[rid]='\n\n'.join(dict.fromkeys(x for x in texts if x))
  e['reading_explanation']=explanations[rid];evidence[rid]=e
  ps=pages(e)
  for r in bare[rid]:
   for key in ['页码','原件核实页']:
    ps.update(int(n)for n in re.findall(r'\d+',r.get(key,'')))
  # The original page count is part of the frozen manifest.
  count=int(manifest[rid]['总页数']);ps={p for p in ps if 1<=p<=count}
  page_map[rid]=sorted(ps)
 assert legacy_matched==304,('old inference evidence coverage',legacy_matched)
 assert unit_matched==30,('unit evidence coverage',unit_matched)
 def years(rid):
  src=flagged[rid]or selected[rid]
  return '、'.join(sorted({r['fiscal_year']for r in src}))or'、'.join(sorted({r['预测期']for r in bare[rid]}))or'见原文说明'
 def adopted(rid):return '\n'.join(point(r)for r in(flagged[rid]or selected[rid]))or'尚未确定归母采用值'
 def page_text(rid):return '、'.join(map(str,page_map[rid]))or'请查看完整原件'
 order={key:i for i,key in enumerate(GROUPS)}
 sorted_ids=sorted(ids,key=lambda rid:(order[assigned[rid]],catalog[rid]['org'],catalog[rid]['stock_name'],catalog[rid]['report_date'],int(rid)))
 overview=[];unresolved=[];extra=[];raw=[]
 for rid in sorted_ids:
  c=catalog[rid];g=assigned[rid];label=GROUPS[g][0].split('_',1)[1];s=status[rid]
  # A full explanation for every fiscal year is in the annual detail and note.
  brief=explanations[rid].split('\n\n')[0]
  row=[rid,c['stock_name'],c['org'],'、'.join(sorted(byline[rid])),c['report_date'],label,GROUPS[g][2],years(rid),adopted(rid),brief,GROUPS[g][3],page_text(rid),pdf_links[rid]]
  if rid in main_ids:overview.append(row)
  else:extra.append(row)
  if g in ['owner','conflict']:
   values=[]
   for r in bare[rid]:
    values.append(f"{r['预测期']}，第{r['页码']}页，{r['哪张表']}“{r['原行名']}”：{r['原行金额']}{r['核实单位']or r['原单位']or'（单位未闭合）'}")
   values=list(dict.fromkeys(values))
   if g=='conflict':values=list(dict.fromkeys(r['evidence_text']for r in hard[rid]))
   unresolved.append([rid,c['stock_name'],c['org'],c['report_date'],label,'\n'.join(values)or s['原文要点'],explanations[rid],GROUPS[g][3],page_text(rid),pdf_links[rid]])
  for r in bare[rid]:raw.append([rid,c['stock_name'],c['org'],r['预测期'],r['哪张表'],r['页码'],r['原行名'],r['原行金额'],r['原单位']or'原记录未列',r['核实单位']or'未另补',r['核实币种']or r['币种']or'原文未明示',readable(r['核对说明']),pdf_links[rid]])
 tables=[
  {'name':'总表321','headers':['报告ID','公司','券商','原库署名','报告日期','类别','当前处理','涉及财年','已有暂用金额','为何仍未确认','核查要点','原件物理页','原件入口'],'rows':overview},
  {'name':'尚未采用146','headers':['报告ID','公司','券商','报告日期','问题类别','现有原文金额','为何未采用','核查要点','原件物理页','原件入口'],'rows':unresolved},
  {'name':'暂用175年度明细','headers':['报告ID','公司','券商','报告日期','类别','财年','暂用原印数','当前读取单位','币种与研究处理','原标签','原件页码','暂用依据及原数对照','核查要点','原件入口'],'rows':detail_rows},
  {'name':'原文净利润及既有说明','headers':['报告ID','公司','券商','原记录期','哪张表','原件页码','原行名','原印金额','原记录单位','既有核对采用单位','原文币种','既有解释（仍需核查）','原件入口'],'rows':raw},
  {'name':'附录39不计入321','headers':['报告ID','公司','券商','原库署名','报告日期','类别','当前处理','涉及财年','已找到的利润金额','为何受限','核查要点','原件物理页','原件入口'],'rows':extra},
 ]
 cleaned=0
 for t in tables:
  t['headers']=['原库报告日期'if name=='报告日期'else name for name in t['headers']]
  t['columnWidths']={'原库署名':240,'当前处理':300,'涉及财年':150,'已有暂用金额':460,'已找到的利润金额':460,'现有原文金额':500,
   '为何仍未确认':540,'为何未采用':540,'为何受限':540,'核查要点':400,'暂用依据及原数对照':650,'既有解释（仍需核查）':600}
  for row in t['rows']:
   for i,v in enumerate(row):
    if isinstance(v,str)and BAD_XML.search(v):row[i]=BAD_XML.sub(' ',v);cleaned+=1
    if isinstance(row[i],str)and len(row[i])>32767:raise ValueError((t['name'],'text exceeds Excel limit'))
 (data/'表格输入.json').write_text(json.dumps(tables,ensure_ascii=False))
 (data/'逐篇完整依据.jsonl.gz').parent.mkdir(exist_ok=True)
 with gzip.open(data/'逐篇完整依据.jsonl.gz','wt',encoding='utf-8')as f:
  for rid in sorted_ids:f.write(json.dumps(evidence[rid],ensure_ascii=False)+'\n')
 write_csv(data/'原始净利润及既有解释.csv.gz',[r for rows in bare.values()for r in rows])
 write_csv(data/'带推定标记的研究输入.csv.gz',[r for rows in flagged.values()for r in rows])
 write_csv(data/'来源层原数.csv.gz',[r for rows in selected.values()for r in rows])
 write_csv(data/'报告处理记录.csv.gz',[status[rid]for rid in sorted_ids])
 notes=out/'逐篇说明';notes.mkdir(exist_ok=True)
 for rid in sorted_ids:
  c=catalog[rid];g=assigned[rid]
  chunks=[f"{c['stock_name']}｜{c['org']}｜报告{rid}｜{c['report_date']}",GROUPS[g][2],f"[打开完整原件](../{pdf_links[rid]})；表内页码为PDF物理页：{page_text(rid)}。",'核查要点：'+GROUPS[g][3],explanations[rid]]
  if bare[rid]:
   chunks.append('原文净利润及既有说明：')
   for r in bare[rid]:chunks.append(f"{r['预测期']}，第{r['页码']}页，{r['哪张表']}“{r['原行名']}”：{r['原行金额']}{r['核实单位']or r['原单位']}。\n\n既有解释（仍需核查）：{readable(r['核对说明'])}")
  (notes/(rid+'.md')).write_text('\n\n'.join(chunks)+'\n')
 (out/'先看这里.md').write_text('先打开“净利润未确认项核查.xlsx”。\n\n总表321按报告去重：143份归母尚未取定、3份原文冲突；另175份已有暂用值，其中124份归属推定、41份来源取舍、10份单位推定。原文净利润和完整说明另列，年度明细多行不代表报告数增加。\n\n另外39份单列附录：38份币种受限、1份公司代码映射未定，不计入321。\n\n360份完整原始PDF全部放在“原件”中，按问题分类。请先完整解压，保持Excel与“原件”文件夹的位置关系，便可点表内链接。页码从PDF第一张起算。每份报告另有“逐篇说明/报告ID.md”。\n\n可以先看单位、来源取舍、归属推定，再看原文冲突和归母未定。“同意暂用”与“原文已经明确”是两种结论。\n\n本包对应2026-12-01冻结库及已有研究结果，未重新改动任何预测原数。\n')
 summary={'source_pool_sha256':sha(d/'identity_source_audit/final_pool/selected_parent_pool.csv.gz'),'main_reports':321,'appendix_reports':39,
  'group_counts':{g:len(v)for g,v in groups.items()},'original_PDFs':pdf_audit,'tables':[{'name':t['name'],'rows':len(t['rows'])}for t in tables],
  'old_inference_explanations_joined':legacy_matched,'unit_evidence_rows_joined':unit_matched,'reader_control_characters_cleaned':cleaned,
  'main_IDs':sorted(main_ids,key=int),'appendix_IDs':sorted(groups['currency']|groups['code'],key=int),'prediction_values_modified':False}
 (data/'范围与原件核验.json').write_text(json.dumps(summary,ensure_ascii=False,indent=2)+'\n')
 print(json.dumps({k:v for k,v in summary.items()if k not in ['original_PDFs','main_IDs','appendix_IDs']},ensure_ascii=False),flush=True)


def add_filters(path,tables):
 """Add plain native AutoFilters, preserving all authored cells and styles."""
 ns='http://schemas.openxmlformats.org/spreadsheetml/2006/main';ET.register_namespace('',ns)
 temp=path.with_suffix('.filtered.tmp')
 with zipfile.ZipFile(path)as src,zipfile.ZipFile(temp,'w',zipfile.ZIP_DEFLATED,compresslevel=6)as dst:
  for info in src.infolist():
   data=src.read(info.filename)
   m=re.fullmatch(r'xl/worksheets/sheet(\d+)\.xml',info.filename)
   if m:
    index=int(m[1])-1;t=tables[index];root=ET.fromstring(data);tag='{'+ns+'}'
    for old in root.findall(tag+'autoFilter'):root.remove(old)
    col='';n=len(t['headers'])
    while n:n,x=divmod(n-1,26);col=chr(65+x)+col
    filt=ET.Element(tag+'autoFilter',{'ref':f'A1:{col}{len(t["rows"])+1}'})
    root.insert(list(root).index(root.find(tag+'sheetData'))+1,filt)
    pane=root.find(tag+'sheetViews/'+tag+'sheetView/'+tag+'pane')
    if pane is not None:pane.set('xSplit','2');pane.set('topLeftCell','C2');pane.set('activePane','bottomRight')
    for selection in root.findall(tag+'sheetViews/'+tag+'sheetView/'+tag+'selection'):
     selection.set('pane','bottomRight');selection.set('activeCell','C2');selection.set('sqref','C2')
    data=ET.tostring(root,encoding='utf-8',xml_declaration=True)
   dst.writestr(info,data)
 temp.replace(path)


def finish(a):
 root=Path(__file__).resolve().parents[1];out=a.out;book=out/'净利润未确认项核查.xlsx';tables_path=out/'数据/表格输入.json';tables=json.loads(tables_path.read_text())
 add_filters(book,tables)
 build_path=Path(str(book)+'.build.json')
 if build_path.exists():
  build=json.loads(build_path.read_text());build['artifact_export_sha256']=build['sha256'];build['sha256']=sha(book)
  build.update(nativeAutoFiltersAdded=True,frozenLeadingColumns=2)
  build_path.write_text(json.dumps(build,ensure_ascii=False,indent=2)+'\n')
 subprocess.run([sys.executable,str(root/'scripts/parent_forecast_research/verify_plain_research_tables.py'),str(tables_path),str(book),'--out',str(out/'数据/工作簿逐格核验.json')],check=True)
 audit=json.loads((out/'数据/范围与原件核验.json').read_text())
 assert len(list((out/'原件').rglob('*.pdf')))==360,'Unexpected extra or missing PDFs in the review package'
 for r in audit['original_PDFs']:assert sha(out/r['file'])==r['sha256']
 # The independent review audit is supplied by a separate reader.
 independent=Path('/private/tmp/profit_review_360_audit.json')
 if independent.exists():
  other=json.loads(independent.read_text())
  assert set(other['main_ids'])==set(audit['main_IDs'])and set(other['extra_ids'])==set(audit['appendix_IDs'])
  assert other['source_pool_sha256']==audit['source_pool_sha256']
  shutil.copy2(independent,out/'数据/独立集合审计.json')
 with zipfile.ZipFile(book)as z:
  ns={'s':'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
  for i,t in enumerate(tables,1):
   doc=ET.fromstring(z.read(f'xl/worksheets/sheet{i}.xml'))
   assert doc.find('s:autoFilter',ns)is not None
   pane=doc.find('s:sheetViews/s:sheetView/s:pane',ns)
   assert pane.get('xSplit')=='2'and pane.get('ySplit')=='1'and pane.get('topLeftCell')=='C2'
 listing=[{'path':str(f.relative_to(out)),'bytes':f.stat().st_size,'sha256':sha(f)}for f in sorted(out.rglob('*'))if f.is_file()and f.name!='文件清单.json']
 (out/'文件清单.json').write_text(json.dumps({'main_reports':321,'appendix_reports':39,'files':listing},ensure_ascii=False,indent=2)+'\n')
 archive=out.parent/(out.name+'.zip')
 with zipfile.ZipFile(archive,'w',zipfile.ZIP_DEFLATED,compresslevel=6)as z:
  for f in sorted(out.rglob('*')):
   if f.is_file():z.write(f,str(Path(out.name)/f.relative_to(out)))
 with zipfile.ZipFile(archive)as z:
  assert z.testzip()is None
  for r in listing:assert hashlib.sha256(z.read(str(Path(out.name)/r['path']))).hexdigest()==r['sha256']
 result={'status':'PASS','main_reports':321,'appendix_reports':39,'original_PDFs_included':360,'all_PDF_SHA_matched':True,'archive':str(archive),'archive_bytes':archive.stat().st_size,'archive_sha256':sha(archive),'files_verified':len(listing)}
 (archive.with_suffix('.verification.json')).write_text(json.dumps(result,ensure_ascii=False,indent=2)+'\n');print(json.dumps(result,ensure_ascii=False),flush=True)


if __name__=='__main__':
 p=argparse.ArgumentParser(description=__doc__);p.add_argument('phase',choices=['prepare','finish'])
 p.add_argument('--data',type=Path,default=Path('data/parent_forecast_research_20261202'));p.add_argument('--base',type=Path,default=Path('data/profit_original_census_20261201'))
 p.add_argument('--originals',type=Path,required=True);p.add_argument('--out',type=Path,required=True)
 a=p.parse_args();prepare(a)if a.phase=='prepare'else finish(a)
