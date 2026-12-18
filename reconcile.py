"""Cross-check single-property monthly and annual evidence packages."""
import re, sys
from decimal import Decimal as D, ROUND_HALF_UP
from io import BytesIO
from zipfile import ZipFile, BadZipFile
from openpyxl import load_workbook
from statistics import median
import policy
from annual import load
from periods import N,M,read,audit,require

SHEETS='预算明细 预算汇总 预算编制说明 月度部门损益 年度部门损益 分摊规则 管理费计算 部门分摊'.split()
DEPTS=['客房部','餐饮部','其他业务部']
def amount(x):
    require(type(x) in (int,float,D) and D(str(x)).is_finite(),'缺少有效数值或公式无缓存')
    return D(str(x))

def money(x):
    return x.quantize(D('.01'),rounding=ROUND_HALF_UP)

def pct(x):
    if isinstance(x,str) and x.endswith('%'):return D(x[:-1])/100
    return amount(x)

def put(d,k,v):
    require(k not in d,'重复记录 '+str(k))
    d[k]=v

def direction(b,a):
    if b==0:return '零基数，仅列差额'
    if b<0:
        if a>=0:return '扭亏为盈' if a else '实现盈亏平衡'
        return '增亏' if a<b else '减亏' if a>b else '亏损持平'
    return '由盈转亏' if a<0 else f'{a/b:.2%}'

def materials(path,depts=DEPTS):
    sheets={}
    docs=[]
    with ZipFile(path) as z:
        require(sum(i.file_size for i in z.infolist())<100000000,'补充材料过大')
        for f in z.infolist():
            if f.filename.lower().endswith('.md'):
                s=z.read(f).decode('utf-8-sig')
                if '合同编号' in s:docs.append(s)
            if not f.filename.lower().endswith('.xlsx'):continue
            stream=BytesIO(z.read(f))
            with ZipFile(stream) as pack:
                require(sum(i.file_size for i in pack.infolist())<64000000,'工作簿过大')
            w=load_workbook(stream,read_only=True,data_only=True)
            try:
                for s in w:
                    if s.title not in SHEETS:continue
                    header,*rows=s.values
                    if s.title in ('月度部门损益','年度部门损益'):
                        j=2 if s.title.startswith('月') else 1
                        require(list(header[j:j+3])==depts,'部门列顺序或名称不符')
                    if s.title in ('预算明细','预算汇总','管理费计算','部门分摊'):
                        require('万元' in str(header),'请核实金额单位')
                    put(sheets,s.title,[r for r in rows if r[0]!=None])
            finally:w.close()
    require(set(sheets)==set(SHEETS),'缺表 '+str(set(SHEETS)-set(sheets)))
    return [sheets[k] for k in SHEETS],docs

def contract(docs,year,hotel):
    require(len(docs)==1,'需要唯一合同文本')
    s=docs[0].replace('*','')
    require(hotel in s and re.search(fr'自{year}年1月1日',s),'主体或合同首年不匹配')
    def rate(pattern):
        hits=re.findall(pattern,s)
        require(len(hits)==1,'无法唯一确认计费公式')
        x=D(hits[0])/100
        require(0<=x<=1,'费率越界')
        return x
    require(all(q in s for q in ['按季度结算','各部门总收入占酒店总收入','预算GOP以双方确认','不含租金、折旧摊销及税费']) and not any(q in s for q in ['封顶','累进','补充协议','分档']),'条款需人工解释')
    return rate(r'按酒店总收入的([0-9.]+)%按月计提基础管理费'),rate(r'按自然年度实际GOP超出预算GOP部分的([0-9.]+)%计提奖励管理费')

def checked_rates(docs,year,hotel,profile):
    rates=contract(docs,year,hotel)
    if profile:
        require((pct(profile['基础费率']),pct(profile['奖励费率']))==rates,'配置费率与合同不符')
    return rates

def review(data,sheets,docs,profile=None):
    depts=profile["部门"] if profile else DEPTS
    require(len(depts)==len(set(depts))==3,"须指定三个不同部门")
    u,v,instructions,l,h,rules,t,p=sheets
    year=int(u[0][0][:4])
    hotel=u[0][1]
    require(year in data and year-1 in data,'需要预算年度及上年完整月报')
    issues=[]
    checks=0
    def check(label,a,b,tol='0.00001'):
        nonlocal checks
        checks+=1
        if abs(a-b)>D(tol):issues.append(f'{label} 列示 {a}，复算 {b:.5f}')
    for y in (year-1,year):
        issues.extend(audit(y,data[y])[3])
    def month(s):
        hit=re.fullmatch(fr'{year}年(\d+)月',s)
        require(hit and int(hit[1]) in M,'期间不符 '+str(s))
        return int(hit[1])
    def actual(m,k,y=year):return amount(data[y][m][k][0])
    def total(k):return sum(actual(m,k) for m in M)
    U,A,L,V,H,T,P={},{},{},{},{},{},{}
    for i,x in enumerate(u,2):
        m=month(x[0])
        require(x[1]==hotel,'主体混用')
        dep,k=x[2],x[4]
        b,a,d=map(amount,x[5:8])
        check(f'预算明细 H{i}',d,a-b)
        if b:check(f'预算明细 I{i}',pct(x[8]),d/b,'0.000051')
        if dep in depts:put(A,(m,dep,k),(b,a))
        else:
            require(dep in ['酒店合计','酒店本部'],'未知部门')
            put(U,(m,k),b)
            check(f'预算明细 G{i}',a,actual(m,k))
    for x in v:put(V,x[1],x)
    for x in h:put(H,x[0],x)
    for x in l:put(L,(month(x[0]),x[1]),x)
    for rows,d in [(t,T),(p,P)]:
        for x in rows:put(d,x[0],x)
    require(len(U)==204 and len(A)==360 and len(L)==144 and len(H)==12 and len(V)==17,'科目数或期间不完整')
    def budget(k):return sum(U[m,k] for m in M)
    def gap(k):return total(k)-budget(k)
    for k in N:
        for j,val in enumerate([budget(k),total(k),gap(k)],2):check('预算汇总 '+k,amount(V[k][j]),val)
    if profile:
        require(profile['酒店']==hotel and profile['年度']==year and profile['依据'].strip(),'配置主体、年度或依据不符')
    params=policy.validate(profile['预算'] if profile else policy.extract(instructions))
    ratios=policy.allocation(rules)
    if profile and "分摊" in profile:
        supplied=profile['分摊']
        require(set(supplied)==set(N[4:10]),'配置分摊科目不完整')
        approved=policy.allocation([(k,'固定比例',*v) if isinstance(v,list) else (k,v) for k,v in supplied.items()])
        for k in ratios:
            require(tuple(approved[k][:5])==tuple(ratios[k][:5]) if approved[k][1]=='固定比例' else approved[k][1]==ratios[k][1],'配置与表内分摊不一致 '+k)
    mix=[]
    sims=[]
    tails=[]
    for m in M:
        b=[U[m,k] for k in N]
        targets=policy.targets(params,m,{k:actual(m,k,year-1) for k in N[:3]},b)
        for k,q in zip(N,targets):check(f'{m}月预算 {k}',U[m,k],q,'0.005001')
        for k in N[:11]+['GOP']:
            row=L[m,k]
            for j,val in enumerate([sum(map(amount,row[2:5])),actual(m,k),amount(row[5])-amount(row[6])],5):
                check(f'{m}月部门表 {k} 第{j+1}列',amount(row[j]),val)
        for i,dep in enumerate(depts):
            for k in N[:3]+N[4:10]+['GOP']:
                check(f'{m}月{dep} {k}',A[m,dep,k][1],amount(L[m,k][i+2]))
            for idx in [0,1]:
                def val(k):return A[m,dep,k][idx]
                def base(k):return actual(m,k) if idx else U[m,k]
                label=f'{m}月{dep}'+('实际' if idx else '预算')
                for j,k in enumerate(N[:3]):check(label+k,val(k),base(k) if i==j else 0)
                revenue=sum(val(k) for k in N[:3])
                if idx:
                    check(label+'总收入',amount(L[m,'总收入'][i+2]),revenue)
                    check(label+'变动成本',amount(L[m,N[10]][i+2]),sum(val(k) for k in N[4:10]))
                raw=alt=revenue
                for k in N[4:10]:
                    rule=ratios[k]
                    require(rule[1] in ['固定比例','当月部门收入占比'],'分摊规则无法解析')
                    rate=pct(rule[i+2]) if rule[1]=='固定比例' else revenue/base('总收入')
                    alt-=base(k)*rate
                    if not idx and rule[1]=='当月部门收入占比':
                        actual_mix=base(k)*amount(L[m,'总收入'][i+2])/actual(m,'总收入')
                        raw-=actual_mix
                        mix.append((m,dep,k,val(k),base(k)*rate,actual_mix))
                    else:
                        raw-=base(k)*rate
                        check(label+k+'分摊',val(k),base(k)*rate,'0.005001')
                rebuilt=revenue-sum(val(k) for k in N[4:10])
                if not idx:
                    sims.append((dep,money(alt)))
                if abs(val('GOP')-rebuilt)>0 and abs(val('GOP')-raw)<=D('.005001'):
                    tails.append(label)
                elif abs(val('GOP')-rebuilt)>0 and abs(val('GOP')-alt)<=D('.005001'):
                    tails.append(label)
                else:
                    check(label+'GOP',val('GOP'),rebuilt)
    for k,x in H.items():
        for i in range(1,7):check('年度部门 '+k+str(i),amount(x[i]),sum(amount(L[m,k][i+1]) for m in M))
    out=[f'# {hotel} · {year} 年度经营复核｜业主会议底稿', '', '## 会议摘要', '',f'总收入较预算 {gap("总收入"):+.2f}，GOP 较预算 {gap("GOP"):+.2f}，净利润较预算 {gap("净利润"):+.2f}。','预算复算依据为'+(profile['依据'] if profile else '工作簿的预算编制说明')+'。','单位为万元。预算以送审表为基准，未验证双方签批。','','## 预算与实际','','|科目|预算|月报汇总|实际减预算|完成率或状态|','|---|---:|---:|---:|---|']
    for k in N:
        out.append(f'|{k}|{budget(k):.2f}|{total(k):.2f}|{gap(k):+.2f}|{direction(budget(k),total(k))}|')
    out+=['','## 关键月份与基数核查','']
    for k in ['其他收入','维修费','折旧摊销','租金','税费']:
        m=max(M,key=lambda j:abs(actual(j,k)-U[j,k]))
        out.append(f'- {k}最大偏离在{m}月。上年 {actual(m,k,year-1):.2f}，预算 {U[m,k]:.2f}，实际 {actual(m,k):.2f}，偏离 {actual(m,k)-U[m,k]:+.2f}。')
    for k in N[:3]:
        values=[actual(m,k,year-1) for m in M]
        mid=median(values)
        for m,x in enumerate(values,1):
            if mid>0 and abs(x-mid)>max(mid*D('.5'),median(abs(z-mid) for z in values)*D('4.5')):
                out.append(f'- {m}月{k}上年基数 {x:.2f} 偏离上年月中位数 {mid:.2f}。请核实是否属于可重复业务。')
    for m in M:
        k='净利润'
        if U[m,k]<=0 or actual(m,k)<0:
            out.append(f'- {m}月净利润预算 {U[m,k]:.2f}，实际 {actual(m,k):.2f}，{direction(U[m,k],actual(m,k))}，差额 {actual(m,k)-U[m,k]:+.2f}。')
    out+=['','## 利润与分摊','','GOP 差额 %.2f，GOP 以下费用偏差合计 %+.2f，净利润差额 %.2f。税费归属须按税种确认。'%(gap('GOP'),gap('GOP')-gap('净利润'),gap('净利润')),'','|部门|预算GOP|实际GOP|差额|维修分摊超支|仅还原维修差额后GOP|','|---|---:|---:|---:|---:|---:|']
    for dep in depts:
        def dep_sum(k,j):return sum(A[m,dep,k][j] for m in M)
        target,x=dep_sum('GOP',0),dep_sum('GOP',1)
        delta=dep_sum('维修费',1)-dep_sum('维修费',0)
        out.append(f'|{dep}|{target:.2f}|{x:.2f}|{x-target:+.2f}|{delta:+.2f}|{x+delta:.2f}|')
    out+=['',f"部门 GOP 合计减酒店 GOP 为 {amount(H['GOP'][4])-total('GOP'):+.2f}。各项分摊按月独立舍入可能产生尾差。还原值只用于敏感性分析，不能认定全部维修都不可控。"]
    if mix:
        fits=lambda j:sum(abs(row[3]-row[j])<=D('.005001') for row in mix)
        out+=['','## 重点核查｜预算分摊是否使用了实际收入结构','',f'按月、部门和费用逐行复算 {len(mix)} 笔预算分摊。以预算收入占比计算有 {fits(4)} 笔吻合，以实际收入占比计算有 {fits(5)} 笔吻合。容差为 0.005 万元。','', '以下假设仅将上述预算分摊改为当月预算收入占比。按未舍入的分摊额计算每月部门 GOP，再按0.01万元舍入后汇总。','', '|部门|原预算GOP|模拟预算GOP|实际减模拟预算|原评价 → 模拟评价|','|---|---:|---:|---:|---|']
        for dep in depts:
            diff=sum(row[3]-money(row[4]) for row in mix if row[1]==dep)
            old=sum(A[m,dep,'GOP'][0] for m in M)
            real=sum(A[m,dep,'GOP'][1] for m in M)
            new=sum(v for key,v in sims if key==dep)
            status=lambda x:'达标' if real>=x else '未达标'
            out.append(f'|{dep}|{old:.2f}|{new:.2f}|{real-new:+.2f}|{status(old)} → {status(new)}|')
        out+=['','此处达标只表示部门 GOP 达到对应预算。酒店总预算不变。先索取年初冻结预算、分摊模型和调预算审批单，确认是否属于获批的动态分摊。数值重合无法证明事后改表。','','|月份及部门|科目|原预算分摊|预算收入占比法|实际收入占比法|','|---|---|---:|---:|---:|']
        for m,dep,k,x,bv,av in sorted(mix,key=lambda row:-abs(row[3]-row[4]))[:6]:
            out.append(f'|{m}月{dep}|{k}|{x:.2f}|{bv:.2f}|{av:.2f}|')
    out+=['','## 管理费与业主收益','']
    try:
        basic,bonus=checked_rates(docs,year,hotel,profile)
        require(total('总收入')>0,'管理费分摊分母非正')
        quarters=[sum(money(actual(m,'总收入')*basic) for m in M[i:i+3]) for i in range(0,12,3)]
        base=sum(quarters)
        reward=money(max(D(0),gap('GOP'))*bonus)
        fee=base+reward
        check('基本费基数',amount(T['基础管理费'][2]),total('总收入'))
        check('奖励基数',amount(T['奖励管理费'][2]),max(D(0),gap('GOP')))
        for k,x in [('基础管理费',basic),('奖励管理费',bonus)]:check(k+'费率',pct(T[k][3]),x)
        for k,x in [('基础管理费',base),('奖励管理费',reward),('应收管理费合计',fee)]:check(k,amount(T[k][5]),x)
        for i,dep in enumerate(depts):
            share=total(N[i])/total('总收入')
            check(dep+'占比',pct(P[dep][2]),share,'.000051')
            for j,x in [(1,total(N[i])),(3,money(base*share)),(4,money(reward*share)),(5,money(base*share)+money(reward*share))]:
                check(dep+'管理费分摊列'+str(j+1),amount(P[dep][j]),x)
        check('分摊合计',sum(amount(P[dep][5]) for dep in depts),fee)
        out += [f'按第5条识别基础费率 {basic:.2%}，超额奖励率 {bonus:.2%}。基础费逐月保留两位万元，季度合计依次为 '+ '、'.join(f'{v:.2f}' for v in quarters)+'。',f'基础费 {base:.2f}，奖励费 {reward:.2f}，合计 {fee:.2f}。若仅还原维修超预算金额，模拟 GOP 为 {total("GOP")+gap("维修费"):.2f}，对应奖励费 {money(max(D(0),gap("GOP")+gap("维修费"))*bonus):.2f}。',f'现有报表无管理费单列行。若全额另付、尚未计入且税费不变，模拟扣费后收益 {total("净利润")-fee:.2f}。若已经归集，不再扣减。']
        if not all(name in docs[0] for name in ['人力成本分摊','维修费分摊']):
            out.append('合同中未检出人工和维修固定分摊表的常见比例写法。请查双方确认的附件，勿将管理费分摊条款直接用于成本分摊。')
    except ValueError as exc:out.append('暂停合同自动试算。'+str(exc))
    out+=['','## 复核记录','',f'常规比较 {checks} 项，另列双口径分摊复算。部门月度 GOP 与已舍入明细不一致但按未舍入分摊复算吻合共 {len(tails)} 笔，单列为尾差候选。以下列示跨表及源月报待核提示共 {len(issues)} 项。']+['- '+x for x in issues]
    out+=['','## 建议在结算前补齐的证据','','1. 工程与财务提供维修清单、验收、资本性支出认定及相应授权。','2. 经营部门提供高基数收入合同、延续订单与预算审批记录。','3. 财务逐季匹配管理费凭证、结算单、签收日期与付款记录，核对约定付款期限。','4. 人事与业主代表确认考核分摊附件，区分部门可控项目和分摊项目。']
    return '\n'.join(out)

if __name__=='__main__':
    try:
        require(len(sys.argv) in (3,4),'用法：reconcile.py 月报.zip 材料.zip [配置.json]')
        cfg=load(sys.argv[3]) if len(sys.argv)==4 else None
        if len(sys.argv)==4:require(isinstance(cfg,dict) and cfg,'配置不得为空')
        print(review(read(sys.argv[1]),*materials(sys.argv[2],cfg['部门'] if cfg else DEPTS),cfg))
    except (ValueError,IndexError,KeyError,TypeError,ArithmeticError,BadZipFile,OSError) as exc:sys.exit('请核实输入结构或条件 '+str(exc))
