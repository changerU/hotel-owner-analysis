"""Local wide-format P&L screening. Amounts normalized to 万元."""
import argparse
import math
import re
from statistics import median
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter as col

MONTHS=list(range(1,13))
ALL=MONTHS+[13]
NAMES='客房收入 餐饮收入 其他收入 总收入 人力成本 餐饮成本 OTA佣金 能源费 营销费 维修费 变动成本合计 租金 折旧摊销 GOP 营业利润 税费 净利润'.split()
KPI='可售房晚 出租率 ADR RevPAR'.split()
RATIOS={'客房收入占比':0,'餐饮收入占比':1,'人力成本率':4,'餐饮成本率':5,'OTA佣金率':6,'能源费率':7,'营销费率':8,'维修费率':9,'GOP率':13,'营业利润率':14,'税费率':15,'净利率':16}
DEN={5:1,6:0}
RULES={2:'收入明细、合同和跨期凭证，核实一次性项目',4:'工资、工时、外包及计提期间',5:'餐饮盘点、报损及宴会结构',6:'付佣间夜、渠道流水与结算费率',7:'抄表周期、用量及单价',8:'投放合同及可归因订单',9:'工程验收、发票、资本化依据及结算期',11:'租约、补租与调整通知',12:'资产卡片和补提明细',15:'分税种明细及汇算调整'}
ALIASES={'客房营收':'客房收入','餐饮营收':'餐饮收入','营业总收入':'总收入','营业收入':'总收入','收入合计':'总收入','人工成本':'人力成本','能源费用':'能源费','市场营销费':'营销费','维修费用':'维修费','房租':'租金','折旧及摊销':'折旧摊销','经营毛利':'GOP','入住率':'出租率','可售间夜':'可售房晚','平均房价ADR':'ADR','平均房价':'ADR'}
def norm(x):
    return re.sub(r'\s+|[（(].*?[)）]','',str(x)).upper()

def month(x):
    t=str(x).strip()
    if t in ('全年','全年合计','合计','全年累计','年度合计'):return 13
    hit=re.fullmatch(r'0?([1-9]|1[012])月?',t)
    return int(hit[1]) if hit else None

def read(path,unit=None):
    book=load_workbook(path,data_only=True,read_only=True)
    tables={}
    warnings=[]
    try:
        for sheet in book:
            rows=sheet.iter_rows(values_only=True)
            for n,row in enumerate(rows,1):
                if n>30:break
                pairs=[(month(v),j) for j,v in enumerate(row) if month(v)]
                if len({m for m,j in pairs if m<13})==12:break
            else:continue
            if n>30:continue
            cols=dict(pairs)
            if len(cols)!=len(pairs):raise ValueError('列重复，请仅保留一组月份与全年列')
            start=min(cols.values())
            names={norm(k):k for k in NAMES+KPI+list(RATIOS)}
            names.update({norm(k):v for k,v in ALIASES.items()})
            found={}
            unknown=[]
            for i,r in enumerate(rows,n+1):
                keys=set(names[norm(v)] for v in r[:start] if norm(v) in names)
                if not keys:
                    if any(isinstance(r[j],(int,float)) for j in cols.values() if j<len(r)):unknown.append(i)
                    continue
                if len(keys)>1:raise ValueError('一行存在多个候选科目')
                key=keys.pop()
                if key in found:raise ValueError('重复科目 '+key)
                found[key]=(i,r)
            kind='PL' if '总收入' in found and 'GOP' in found else 'KPI' if set(found)&set(KPI) else None
            if not kind:continue
            if kind in tables:raise ValueError('发现多张同类表，请先选定单店单年')
            factor=1
            if kind=='PL':
                header=''.join(map(str,row[:start]))
                detected='万元' if '万元' in header else '元' if re.search(r'[（(]元[)）]',header) else None
                if unit and detected and unit!=detected:raise ValueError('指定单位与表头矛盾')
                if not (unit or detected):raise ValueError('请用 --unit 元 或 --unit 万元 明确金额单位')
                factor=1 if (unit or detected)=='万元' else 10000
            if unknown:warnings.append(kind+' 未映射数值行 '+','.join(map(str,unknown))+'，请检查是否遗漏。')
            if 13 not in cols:warnings.append(kind+' 无全年列，已跳过原表全年值校验。')
            data={}
            refs={}
            for key,(i,r) in found.items():
                data[key]={}
                for m,j in cols.items():
                    v=r[j] if j<len(r) else None
                    refs[key,m]=col(j+1)+str(i)
                    if type(v) not in (float,int) or not math.isfinite(v):
                        warnings.append(kind+' '+refs[key,m]+' '+key+' 缺数、非数值或公式无缓存。')
                    else:data[key][m]=v/factor
            tables[kind]=(data,refs)
    finally:book.close()
    if 'PL' not in tables:raise ValueError('未找到含总收入、GOP 和 1月至12月的横向损益表')
    return tables,warnings

def screen(tables,warnings):
    pl,refs=tables['PL']
    k,kr=tables.get('KPI',({},{}))
    p=[pl.get(key,{}) for key in NAMES]
    issues=list(warnings)
    checks=0
    def check(label,x,y,tol=.00501):
        nonlocal checks
        checks+=1
        if abs(x-y)>tol:issues.append(f'{label} 列示 {x:.5f}，复算 {y:.5f}。')
    def full(i):
        if all(m in p[i] for m in MONTHS):return math.fsum(p[i][m] for m in MONTHS)
    for i,key in enumerate(NAMES):
        if key not in pl:issues.append('未映射 '+key+'，依赖检查暂停。')
        elif 13 in p[i] and full(i)!=None:check(refs[key,13]+' '+key,p[i][13],full(i))
    for m in ALL:
        for i,plus,minus in [(3,[0,1,2],[]),(10,list(range(4,10)),[]),(13,[3],[10]),(14,[13],[11,12]),(16,[14],[15])]:
            if all(m in p[q] for q in [i]+plus+minus):
                key=NAMES[i]
                check(refs[key,m]+' '+key,p[i][m],sum(p[q][m] for q in plus)-sum(p[q][m] for q in minus))
        for key,i in RATIOS.items():
            den=p[DEN.get(i,3)].get(m)
            if m in k.get(key,{}) and m in p[i] and den:
                check(kr[key,m]+' '+key,k[key][m],p[i][m]/den,.000051)
    avail,occ,adr,rev=[k.get(key,{}) for key in KPI]
    sold={}
    for m in MONTHS:
        if m in avail and m in occ:
            if avail[m]<=0 or not 0<=occ[m]<=1:
                issues.append(str(m)+'月可售房晚或出租率越界。')
                continue
            sold[m]=avail[m]*occ[m]
            if m in p[0]:
                if m in adr:check(refs[NAMES[0],m]+' 客房收入量价核对',p[0][m],sold[m]*adr[m]/10000)
                if m in rev:check(kr['RevPAR',m]+' RevPAR',rev[m],p[0][m]*10000/avail[m])
    notes=[]
    if len(sold)==12 and full(0)!=None:
        a=sum(avail[m] for m in MONTHS)
        s=sum(sold.values())
        r=full(0)*10000
        for key,y in zip(KPI,[a,s/a,r/s if s else None,r/a]):
            if y is not None and 13 in k.get(key,{}):
                check(kr[key,13]+' 全年'+key,k[key][13],y,.000051 if key=='出租率' else .00501)
        if s:notes.append(f'按各月列示出租率推算售出 {s:,.2f} 间夜，全年 ADR {r/s:.2f} 元。出租率可能已舍入，需用实际售出间夜确认。')
    else:notes.append('经营指标不足，未完成全年量价校验。')
    if len(sold)==12 and all(m in adr for m in MONTHS):
        for m in MONTHS:
            if occ[m]>median([occ[j] for j in MONTHS]) and adr[m]==min(adr[j] for j in MONTHS) and adr[m]<median([adr[j] for j in MONTHS]):
                notes.append(f'{m}月出租率 {occ[m]:.2%} 高于月度中位数，ADR {adr[m]:.2f} 元全年最低。请核对团队房、竞争组及渠道净房价，不能仅据此认定降价损失。')
    flags=[]
    for i in RULES:
        absolute=i in (2,11,12)
        den=DEN.get(i,3)
        base={m:1 if absolute else p[den].get(m) for m in MONTHS}
        xs={m:p[i][m]/base[m] for m in MONTHS if m in p[i] and base[m] and base[m]>0}
        if len(xs)<6:
            issues.append(NAMES[i]+' 可比月份不足6个月，暂停筛查。')
            continue
        mid=median(xs.values())
        mad=median(abs(v-mid) for v in xs.values())
        threshold=max(4.5*mad,abs(mid)*.2,1 if absolute else .01)
        for m,x in xs.items():
            if abs(x-mid)<=threshold:continue
            diff=p[i][m]-mid*base[m]
            metric=f'{x:.2f} / {mid:.2f}' if absolute else f'{x:.2%} / {mid:.2%}'
            flags.append((i,m,diff,metric))
        months=[(m,d) for q,m,d,_ in flags if q==i]
        if months and min(d for m,d in months)<0<max(d for m,d in months):
            notes.append(NAMES[i]+'出现反向偏离，'+'、'.join(f'{m}月 {d:+.2f}' for m,d in months)+' 万元。请核对归属期间，不能推定跨期转移。')
        if i in (2,9) and months and full(i) and full(i)>0:
            amount=sum(p[i][m] for m,d in months if d>0)
            if amount:notes.append(f'{NAMES[i]}高值月份合计 {amount:.2f} 万元，占全年该科目 {amount/full(i):.2%}。')
    out=['# 全年经营复核｜业主会议底稿','金额为万元，ADR 和 RevPAR 为元。年度值按月合计。以下判断仅基于所给单年数据。','']
    if all(full(i)!=None for i in (3,13,16)) and full(3)>0:
        out+=[f'全年收入 **{full(3):,.2f}**，GOP **{full(13):,.2f}**（{full(13)/full(3):.2%}），净利润 **{full(16):,.2f}**（{full(16)/full(3):.2%}）。']
        losses=[m for m in MONTHS if p[16][m]<0]
        if losses:out+=['','亏损月份为'+'、'.join(f'{m}月（{p[16][m]:.2f}）' for m in losses)+f'，合计 {sum(p[16][m] for m in losses):.2f}。']
    out+=['','## 勾稽与数据缺口',f'执行 {checks} 次数值比较。下列提示如涉及缺数或口径差异，须先核实再定性。','']+['- '+x for x in (issues or ['已执行的比较未发现超容差差异。'])]
    out+=['','## 重点复核事项','']+['- '+x for x in notes]
    out+=['',f'## {len(flags)} 项月度偏离（按绝对金额排序）','正值表示科目高于参考。其他收入增加对利润方向为正，费用增加方向为负。偏离不能视为实际损失。','','|月份|科目及PL位置|实际额|实际 / 中位数|偏离额|建议索取或核对|','|---|---|---:|---:|---:|---|']
    for i,m,d,metric in sorted(flags,key=lambda x:-abs(x[2])):
        out.append(f'|{m}月|{NAMES[i]} {refs[NAMES[i],m]}|{p[i][m]:.2f}|{metric}|{d:+.2f}|{RULES[i]}|')
    out+=['','## 比较口径','其他收入、租金、折旧摊销比较月金额。餐饮成本以餐饮收入为分母，OTA佣金以全部客房收入为分母，其余费用以总收入为分母。租金、折旧及税费在本表 GOP 以下。','筛查线取中位绝对偏差的4.5倍、中位数绝对值的20%、1万元（比率为1个百分点）三者最大值。偏离额按未舍入中位数计算。该线仅用于内部筛查，无法消除季节性。']
    return '\n'.join(out)

if __name__=='__main__':
    parser=argparse.ArgumentParser()
    parser.add_argument('path')
    parser.add_argument('--unit',choices=['元','万元'])
    args=parser.parse_args()
    try:print(screen(*read(args.path,args.unit)))
    except (ValueError,OSError) as e:parser.error(str(e))
