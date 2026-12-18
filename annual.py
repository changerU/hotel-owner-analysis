"""Annual owner review. No file writes, network calls or assumed contract rates."""
import json
import sys
from decimal import Decimal as D, ROUND_HALF_UP
from pathlib import Path

def need(condition, message):
    if not condition:
        raise ValueError(message)

def num(obj, key, lo=None, hi=None):
    v=obj[key]
    need(type(v) in (D,int,float),key+'须为数字')
    v=D(str(v))
    need(v.is_finite() and abs(v)<=10**15 and v.as_tuple().exponent>=-12,key+'数值无效或超出精度')
    need((lo is None or v>=lo) and (hi is None or v<=hi),key+'超出范围')
    return v

def text(obj,key):
    v=obj[key]
    need(isinstance(v,str) and v.strip() and not any(c in v for c in '\r\n<>|[]'),key+'需填写单行文本')
    return v

def money(v):
    return v.quantize(D('0.01'),rounding=ROUND_HALF_UP)

def show(v):
    return f'{money(v):,.2f}'

def budget(data):
    b=data['预算']
    source=text(b,'来源')
    rooms=num(b,'可售间夜',1)
    need(rooms==int(rooms),'可售间夜须为整数')
    adr=num(b,'房价',0)
    expected=money(rooms*num(b,'出租率',0,1)*adr)
    sales=num(b,'客房收入',0)
    g=sales+num(b,'餐饮收入')+num(b,'其他收入')-num(b,'费用',0)
    gap=g-num(b,'GOP')
    return source,expected,sales-expected,g,gap

def approved(data):
    _,_,diff,g,gap=budget(data)
    need(data['预算']['批准'] is True and not diff and not gap,'预算未批或预算未勾稽')
    return g

def budget_report(data):
    src,room,d,g,gap=budget(data)
    b=data['预算']
    lines=[src+'。客房驱动测算 '+show(room)+' 元，填报减测算 '+show(d)+' 元。',
           '按填报收入重算预算 GOP '+show(g)+' 元，重算减填报 '+show(gap)+' 元。']
    if b.get('批准') is not True or d or gap:
        lines.append('暂停用于考核或超预算计费。请核对批复、可售量、房价与费用明细。')
    else:
        lines.append('预算算术勾稽通过。达成可行性仍需订单、客源及用工依据。')
    return lines

def fee(data):
    c=data['合同']
    a=data['实际']
    need(c['已核对'] is True,'合同版本或适用期间未核实')
    src=text(c,'来源')+' / '+text(a,'来源')+' / '+text(c,'调整依据')
    rev=num(a,'收入')+num(c,'收入调整')
    need(rev>0,'合同收入应为正')
    base=money(rev*num(c,'基本费率',0,1))
    need(type(c['另扣基本费']) is bool,'请确认基本费是否已扣')
    g=num(a,'GOP')+num(c,'收入调整')-num(c,'费用调整')-(base if c['另扣基本费'] else 0)
    mode=c['模式']
    threshold=D(0)
    if mode=='超预算':
        need(c['预算同口径'] is True,'预算与合同口径未确认')
        threshold=approved(data)
    elif mode=='全额单档':
        rate=None
        last=None
        for row in c['档位']:
            edge=num(row,'起点',0)
            need((last is None and edge==0) or (last is not None and edge>last),'档位须从零严格递增')
            last=edge
            pct=num(row,'费率',0,1)
            if g>=rev*edge:
                rate=pct
        need(last is not None,'缺少档位')
        if g<=0:
            rate=D(0)
    else:
        raise ValueError('不支持的计费模式')
    if mode=='超预算':
        rate=num(c,'奖励率',0,1)
    raw=max(g-threshold,D(0))*rate
    cap=None if c['封顶率'] is None else rev*num(c,'封顶率',0,1)
    bonus=money(raw if cap is None else min(raw,cap))
    return src,rev,base,g,threshold,rate,raw,cap,bonus

def fee_report(data):
    src,r,b,g,t,p,raw,cap,z=fee(data)
    c=data['合同']
    total=b+z
    out=[src+'。合同收入 '+show(r)+' 元，基本费 '+show(b)+' 元。',
         '计费 GOP '+show(g)+' 元，门槛 '+show(t)+' 元，选用费率 '+format(p*100,'f')+'%。',
         '奖励费初算 '+show(raw)+' 元，封顶 '+('无' if cap is None else show(cap)+' 元')+'，奖励费 '+show(z)+' 元。',
         '两项合计 '+show(total)+' 元。']
    for key,name,sign in [('申报合计','申报减复算',1),('累计预提','复算减累计预提',-1),('已付','复算减实付',-1)]:
        out.append(name+' '+(show(sign*(num(c,key)-total))+' 元。' if c.get(key) is not None else '待补凭证。'))
    return out+['差额分别核对，不能相加或直接作为付款指令。']

def score(card):
    need(card['批准'] is True,'未见批准方案')
    src=text(card,'来源')
    need(type(card['否决']) is bool,'否决状态待核')
    weight=total=D(0)
    out=[src]
    names=set()
    for row in card['指标']:
        name=text(row,'名称')
        need(name not in names,'指标重名')
        names.add(name)
        t=num(row,'目标')
        x=num(row,'实际',0)
        need(t>0,'非正目标须另核评分曲线')
        w=num(row,'权重',0,1)
        weight+=w
        direction=row['方向']
        need(direction in ('高优','低优'),'方向错误')
        ratio=x/t if direction=='高优' else 2-x/t
        points=100*w*min(num(row,'上限',0),max(D(0),ratio))
        out.append(name+'贡献 '+show(points)+' 分。')
        total+=points
    need(weight==1,'权重合计须等于1')
    if card['否决']:
        total=D(0)
        out.append('触发模拟否决规则，最终归零。')
    out.append('合计 '+show(total)+' 分。')
    if card.get('目标奖金') is not None:
        out.append('模拟奖金 '+show(num(card,'目标奖金',0)*total/100)+' 元。')
    return out

def report(d):
    year=num(d,'年度',1900,9999)
    need(year==int(year),'年度应为整数')
    out=['# '+text(d,'项目')+' · '+str(year)+' 年度复核','金额为人民币元。下列结果按录入条件试算。']
    for title,fn in [('预算',budget_report),('管理费',fee_report),('总经理',lambda x:score(x['总经理'])),('业主内部',lambda x:score(x['业主内部']))]:
        out+=['','## '+title,'']
        try:
            out+=['- '+line for line in fn(d)]
        except (KeyError,ValueError,TypeError,ArithmeticError) as e:
            out+=['**暂停本项**　请核实字段或条件 '+str(e)]
    return '\n'.join(out)

def unique(pairs):
    d={}
    for k,v in pairs:
        need(k not in d,'重复字段 '+k)
        d[k]=v
    return d

def load(path):
    return json.loads(Path(path).read_text(encoding='utf-8-sig'),parse_float=D,object_pairs_hook=unique)

if __name__=='__main__':
    try:
        print(report(load(sys.argv[1])))
    except (OSError,ValueError,IndexError,KeyError,TypeError) as exc:
        sys.exit('输入错误 '+str(exc))
