import csv,sys,math,hashlib
from pathlib import Path
from openpyxl import Workbook,load_workbook
from openpyxl.cell import WriteOnlyCell
from openpyxl.styles import Font,PatternFill,Alignment
from openpyxl.utils import get_column_letter
H='cluster_id 分组 原始题名 中文题名 翻译状态 年份 期刊 作者 DOI PMID 数据库来源 冻结排名 模型分数 医学规则 盲审一 盲审二 盲审三 AI题名摘要初评 全文候选 人工审核状态 训练集 规则冲突 种子编号'.split()
G='01核心保护 02高优先级 03中优先级 04专项复核 05低优先级暂存 06已有初评'.split()
def run(src,dst):
 if Path(dst).exists():raise FileExistsError(dst)
 csv.field_size_limit(10000000)
 with open(src,encoding='utf-8-sig',newline='') as f:
  rd=csv.DictReader(f);assert set([H[i] for i in (0,2,10,13)])<=set(rd.fieldnames)
  rows=[{k:(v or '').strip() for k,v in r.items()} for r in rd]
 ids={r[H[0]] for r in rows};assert rows and len(ids)==len(rows) and '' not in ids,'空或重复ID'
 model=any(r.get('模型分数') for r in rows)
 if model and any(r.get('排序分') for r in rows):
  raise ValueError('模型与规则基线应分文件保存')
 pool=[]
 for r in rows:
  assert r['数据库来源'] and r['医学规则']
  r['done']=r.get('已初评')=='1' or bool(r.get(H[17]))
  v=r.get('模型分数' if model else '排序分','')
  r['冻结排名']=''
  if v:
   score=float(v);assert 0<=score<=1
   if model:r['模型分数']=score
   if not r['done'] and r.get('训练集')!='1':pool.append((score,r))
 for i,(_,r) in enumerate(sorted(pool,key=lambda x:-x[0]),1):r['冻结排名']=i
 a,b=math.ceil(len(pool)/20),math.ceil(len(pool)/5)
 groups=[[] for _ in G]
 for r in rows:
  n=r['冻结排名'] or math.inf
  g=5 if r['done'] else 3 if r.get('专项')=='1' or not r[H[2]] else 0 if r.get('核心')=='1' or r.get('种子编号') else 1 if n<=a else 2 if n<=b else 3 if n==math.inf or any(r.get(k)=='1' for k in ['风险','规则冲突','全文候选']) or any(r.get(k) for k in H[14:17]) else 4
  r['分组']=G[g];groups[g].append(r)
  if not r.get(H[4]):r[H[4]]='缺题名' if not r[H[2]] else '来源待核' if r.get(H[3]) else '待翻译' if g<4 else '范围外'
 w=Workbook(write_only=True);o=w.create_sheet('概览');s=w.create_sheet('文献总表')
 for sheet,widths in [(o,[27,16,16,16,16,18,16]),(s,[21,21,65,57,22,10,30,34,33,15,24,14,14,42,17,17,17,28,14,20,12,14,16])]:
  for i,v in enumerate(widths,1):sheet.column_dimensions[get_column_letter(i)].width=v
  sheet.freeze_panes='B2' if sheet==o else 'C2'
 def cell(sh,x,bg):
  c=WriteOnlyCell(sh,value=x);c.font=Font(color='FFFFFF',bold=True);c.fill=PatternFill('solid',fgColor=bg);return c
 def header(sh,names):sh.append([cell(sh,h,'173451') for h in names])
 header(o,'阅读队列 题录数 题名盲审 题摘初评 全文候选 待题摘初评 待翻译'.split());header(s,H)
 counts=[]
 for i,grp in enumerate(groups):
  nums=[len(grp),sum(any(r.get(k) for k in H[14:17]) for r in grp),sum(r['done'] for r in grp),sum(r.get(H[18])=='1' for r in grp),sum(not r['done'] for r in grp),sum(i<4 and bool(r[H[2]]) and not r.get(H[3]) for r in grp)]
  counts.append(nums);color=['00675D','226AAC','476497','A65B0A','566578','684289'][i];o.append([cell(o,G[i],color)]+nums)
  for r in sorted(grp,key=lambda x:x['冻结排名'] or math.inf):
   line=[]
   for k in H:
    v=r.get(k,'')
    if isinstance(v,str) and len(v)>32767:raise ValueError(r[H[0]]+k)
    c=cell(s,v,color) if k=='分组' else WriteOnlyCell(s,value=v)
    if isinstance(v,str):c.data_type='s'
    if k in H[2:4]:c.alignment=Alignment(wrap_text=True,vertical='top')
    line.append(c)
   s.append(line)
 o.append(['合计']+[sum(x) for x in zip(*counts)])
 o.append(['模型排序' if model else '规则排序','分数不代表纳入概率，低优先级仅暂存；全文候选不重复计数。'])
 s.auto_filter.ref='A1:W'+str(len(rows)+1);w.save(dst)
 w=load_workbook(dst,read_only=True);check=[x[0] for x in w.worksheets[1].iter_rows(min_row=2,max_col=1,values_only=True)];assert len(check)==len(ids) and set(check)==ids;w.close()
 print([x[0] for x in counts],hashlib.sha256(Path(dst).read_bytes()).hexdigest())
if __name__=='__main__':run(*sys.argv[1:])
