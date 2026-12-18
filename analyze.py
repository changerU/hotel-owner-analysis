"""Single-property normalized hotel P&L. All amounts in CNY."""
import csv
import sys
from pathlib import Path
from decimal import Decimal as D, InvalidOperation, ROUND_HALF_UP

HEAD = ['科目','本期实际','本期预算','上年同期']
KEYS = '可售间夜 售出间夜 客房收入 餐饮收入 其他收入 人工成本 餐饮成本 能源费用 渠道佣金 其他费用 报表GOP'.split()
ASK = ['请收益经理按渠道列示间夜、净房价及团队协议价。','请餐饮经理核对宴会场次、每场收入与散客消费。','请财务列示其他收入明细及一次性项目。','请人事核对工时、单价、外包及奖金计提。','请餐饮经理核对采购单价、耗用量和盘存。','请工程部核对用量、单价与抄表周期。','请销售核对付佣间夜、佣金率及结算单。','请财务拆解其他费用并核对跨期入账。']

def read(path):
    if path.suffix.lower()=='.xlsx':
        from openpyxl import load_workbook
        book=load_workbook(path, read_only=True, data_only=False)
        try:
            return list(book['损益表'].values)
        finally:
            book.close()
    with path.open(encoding='utf-8-sig',newline='') as f:
        return list(csv.reader(f))

def parse(rows):
    if not rows or list(rows[0])!=HEAD:
        raise ValueError('请按样表填写四列表头')
    data={}
    for row in rows[1:]:
        if all(v in (None,'') for v in row):
            continue
        k=row[0]
        if len(row)!=4 or k not in KEYS or k in data:
            raise ValueError(f'请核对重复、未知科目或列数：{k}')
        data[k]=row[1:]
    missing=set(KEYS)-data.keys()
    if missing:
        raise ValueError('缺少科目：'+','.join(sorted(missing)))
    return [[data[k][j] for k in KEYS] for j in range(3)]

def validate(col):
    vals=[]
    for k,v in zip(KEYS,col):
        try:
            x=D(str(v))
            if not x.is_finite() or abs(x)>D('1e15'):
                raise ValueError
        except (InvalidOperation,ValueError):
            raise ValueError(k+'缺失、公式或无效金额')
        vals.append(x)
    a,s,r=vals[:3]
    if a<=0 or s<0 or s>a or int(a)!=a or int(s)!=s or (not s and r):
        raise ValueError('间夜或客房收入不匹配，请核对日租及停房')
    return vals

def fmt(x):
    return f'{x.quantize(D(".01"),rounding=ROUND_HALF_UP):,.2f}' if x is not None else '未定义'

def metrics(v):
    a,s,r=v[:3]
    t=sum(v[2:5])
    g=t-sum(v[5:10])
    return [t,g,v[-1],v[-1]-g,s*100/a,r/s if s else None,r/a,g*100/t if t>0 else None,g/a]

def report(rows):
    cols=parse(rows)
    out=['# 单店经营复核','金额单位为元。差额按本期实际减对照期计算。','']
    valid={}
    for label,c in zip(HEAD[1:],cols):
        try:
            valid[label]=validate(c)
        except ValueError as e:
            out.append(f'**{label}暂停分析**　{e}。')
    if HEAD[1] not in valid:
        return '\n'.join(out)
    values={k:metrics(v) for k,v in valid.items()}
    out+=['','|指标|'+'|'.join(valid)+'|','|---|'+'---:|'*len(valid)]
    for i,k in enumerate(['总收入','重算GOP','报表GOP','报表减重算','出租率（%）','ADR','RevPAR','重算GOP率（%）','重算GOPPAR']):
        out.append('|'+k+'|'+'|'.join(fmt(m[i]) for m in values.values())+'|')
    for k,m in values.items():
        if m[3]:
            out.append(f'\n**{k}未勾稽**　报表与重算相差 {fmt(m[3])} 元。请核对遗漏科目、重复归集与调整凭证，暂停确认报表利润归因。')
    x=valid[HEAD[1]]
    for label,b in list(valid.items())[1:]:
        m,n=values[HEAD[1]],values[label]
        d=[(x[i]-b[i])*(1 if i<5 else -1) for i in range(2,10)]
        out+=['',f'## 对比{label}',f'收入差额 {fmt(m[0]-n[0])} 元，重算 GOP 差额 {fmt(sum(d))} 元。']
        if m[0]>n[0] and sum(d)<0:
            out.append('收入增加，重算利润下降。请先核对费用增量。')
        if x[1] and b[1]:
            volume=(x[1]-b[1])*n[5]
            out.append(f'客房收入差额 {fmt(d[0])} 元，其中销量影响 {fmt(volume)} 元，房价影响 {fmt(d[0]-volume)} 元。两项已含在客房收入中。')
        else:
            out.append('存在零售出间夜，暂停量价拆解。')
        out+=['','|科目|实际减对照|对重算 GOP 的影响|','|---|---:|---:|']
        for j in sorted(range(8),key=lambda i:-abs(d[i])):
            out.append(f'|{KEYS[j+2]}|{fmt(x[j+2]-b[j+2])}|{fmt(d[j])}|')
        out+=['',f'报表 GOP 差额 {fmt(m[2]-n[2])} 元，其中未解释差额为 {fmt(m[3]-n[3])} 元。','', '### 建议业主追问']
        bad=sorted((i for i,v in enumerate(d) if v<0),key=lambda i:d[i])[:3]
        out.extend(f'- {KEYS[i+2]}影响 {fmt(d[i])} 元。{ASK[i]}' for i in bad)
        if not bad:
            out.append('没有负向科目贡献。请核对增益是否可持续。')
    return '\n'.join(out)+'\n'

if __name__=='__main__':
    try:
        print(report(read(Path(sys.argv[1]))))
    except (ValueError,KeyError,IndexError,ImportError,OSError) as exc:
        sys.exit('无法分析，请核对输入文件及依赖。'+str(exc))
