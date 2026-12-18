"""Explicit cross-report parameters or strict extraction of the supported statement."""
import re
from decimal import Decimal as D
from periods import N,require

COSTS=N[4:10]+['税费']
LABELS=['人力','餐饮成本','OTA','能源','营销','维修','税费']
BASES=[3,1,0,3,3,3,3]

def extract(rows):
    values={}
    for k,v,*_ in rows:
        require(k not in values,'预算说明有重复项')
        values[k]=str(v)
    revenue=values['收入预算口径']
    costs=values['成本费用预算口径']
    def one(s,pattern):
        hits=re.findall(pattern,s)
        require(len(hits)==1,'未能唯一识别预算参数，请提供配置')
        return D(hits[0])
    out={k:one(revenue,k+r'=上年实际×([0-9.]+)%')/100 for k in N[:3]}
    for k,label in zip(COSTS,LABELS):
        out[k]=one(costs,label+r'([0-9.]+)%')/100
    for k in N[11:13]:
        out[k]=one(costs,k+r'([0-9.]+)万元/月')
    return out

def validate(params):
    require(set(params)==set(N[:3]+COSTS+N[11:13]),'预算参数不全或字段多余')
    for k,v in params.items():
        for x in (v if isinstance(v,list) else [v]):
            require(type(x) in (int,D,float) and D(str(x)).is_finite() and x>=0 and (k not in COSTS or x<=1),'请核实参数 '+k)
        if isinstance(v,list):require(len(v)==12,'月度参数须恰好12项')
    return params

def targets(params,m,prior,b):
    def val(k):
        v=params[k]
        return D(str(v[m-1] if isinstance(v,list) else v))
    x=[prior[k]*val(k) for k in N[:3]]
    costs=[b[i]*val(k) for k,i in zip(COSTS,BASES)]
    return x+[sum(b[:3])]+costs[:-1]+[sum(b[4:10]),val(N[11]),val(N[12]),b[3]-b[10],b[13]-b[11]-b[12],costs[-1],b[14]-b[15]]

def allocation(rows):
    rules={}
    for row in rows:
        k,method=row[:2]
        if k not in N[4:10]:continue
        require(k not in rules,'重复分摊科目 '+k)
        if method=='固定比例':
            xs=[D(x[:-1])/100 if isinstance(x,str) and x.endswith('%') else D(str(x)) for x in row[2:5]]
            require(len(xs)==3 and all(0<=x<=1 for x in xs) and sum(xs)==1,'分摊比例须合计为1 '+k)
            row=(k,method,*xs)
        else:require(method=='当月部门收入占比','未知分摊规则')
        rules[k]=row
    require(set(rules)==set(N[4:10]),'分摊科目缺失')
    return rules
