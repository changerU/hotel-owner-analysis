"""Compare complete calendar years from single-property monthly workbooks."""
from io import BytesIO
from pathlib import Path
from zipfile import ZipFile, BadZipFile
from statistics import median
import re, math, sys
from openpyxl import load_workbook
import scan

N=scan.NAMES
M=scan.MONTHS

def require(ok,msg):
    if not ok:
        raise ValueError(msg)

def parse(raw):
    with ZipFile(BytesIO(raw)) as inner:
        require(sum(f.file_size for f in inner.infolist())<64000000,'工作簿过大')
    book=load_workbook(BytesIO(raw),read_only=True,data_only=True)
    names={scan.norm(k):k for k in N+scan.KPI+list(scan.RATIOS)}
    names.update({scan.norm(k):v for k,v in scan.ALIASES.items()})
    date=None
    result={}
    try:
        for sheet in book:
            rows=sheet.iter_rows(values_only=True)
            header=next(rows,())
            if len(header)<3:continue
            hit=re.fullmatch(r'(\d{4})年(\d{1,2})月',str(header[1]))
            if not hit:continue
            y,m=map(int,hit.groups())
            require(m in M and date in (None,(y,m)),'月份越界或表间冲突')
            date=y,m
            require(re.fullmatch(fr'{y}年0?1-0?{m}月累计(/均值)?',str(header[2])),'累计列期间不匹配')
            unit=str(header[0])
            for i,row in enumerate(rows,2):
                key=names.get(scan.norm(row[0]))
                if not key:
                    require(all(x is None for x in row[1:3]),f'未识别的数值行 {i}')
                    continue
                require(key not in result,'重复科目 '+key)
                require(all(type(x) in (int,float) and math.isfinite(x) for x in row[1:3]),f'{key} 缺数或公式无缓存')
                factor=1
                if key in N:
                    require('万元' in unit or re.search('[（(]元[)）]',unit),'金额单位未确认')
                    factor=1 if '万元' in unit else 10000
                result[key]=(row[1]/factor,row[2]/factor,i)
    finally:book.close()
    require(date and set(N)<=result.keys(),'缺期间或损益科目 '+str(sorted(set(N)-result.keys())))
    return date,result

def read(path):
    data={}
    with ZipFile(path) as z:
        items=[f for f in z.infolist() if f.filename.lower().endswith('.xlsx') and not Path(f.filename).name.startswith('~$')]
        require(items and sum(f.file_size for f in items)<100000000,'无月报或压缩包过大')
        for item in items:
            try:(year,m),rows=parse(z.read(item))
            except ValueError as e:raise ValueError(f'{item.filename} {e}') from e
            group=data.setdefault(year,{})
            require(m not in group,f'{year}年{m}月重复')
            group[m]=rows
    for y,g in data.items():
        require(len(g)==12,f'{y}年缺月 {sorted(set(M)-g.keys())}')
    return data

def audit(y,g):
    warns=[]
    actual={k:{m:g[m][k][0] for m in M} for k in N}
    refs={(k,m):'B'+str(g[m][k][2]) for k in N for m in M}
    sold={}
    supply={}
    count=0
    def check(k,j,target,tol):
        nonlocal count
        count+=1
        value,acc,i=row[k]
        x=(value,acc)[j]
        if abs(x-target)>tol:
            warns.append(f'{y}年{m}月 {k} {"BC"[j]}{i} 列示{x:.5f}，复算{target:.5f}')
    for m in M:
        row=g[m]
        for key in N:
            check(key,1,math.fsum(actual[key][i] for i in range(1,m+1)),.00501)
        for j in (0,1):
            x=[row[k][j] for k in N]
            for i,v in [(3,sum(x[:3])),(10,sum(x[4:10])),(13,x[3]-x[10]),(14,x[13]-x[11]-x[12]),(16,x[14]-x[15])]:
                check(N[i],j,v,.00501)
            for k,i in scan.RATIOS.items():
                base=x[scan.DEN.get(i,3)]
                if k in row and base>0:check(k,j,x[i]/base,.000051)
        if not set(scan.KPI[1:])<=row.keys():
            warns.append(f'{m}月量价指标不足')
            continue
        occ,adr,rp=[row[k][0] for k in scan.KPI[1:]]
        if not (0<occ<=1 and rp>0 and adr>0 and row[N[0]][0]>0):
            warns.append(f'{m}月量价分母无效，暂停拆解')
            continue
        rooms=row[N[0]][0]*10000
        available=row['可售房晚'][0] if '可售房晚' in row else round(rooms/rp)
        if available<=0:
            warns.append(f'{m}月无有效供给')
            continue
        supply[m]=available
        sold[m]=available*occ
        check('RevPAR',0,occ*adr,.0051+.00005*adr+.005*occ)
        check('RevPAR',0,rooms/available,.0051+50/available)
        if len(sold)==m:
            total=row[N[0]][1]*10000
            for k,t,e in [('出租率',sum(sold.values())/sum(supply.values()),.000051),('ADR',total/sum(sold.values()),.00501),('RevPAR',total/sum(supply.values()),.00501)]:
                check(k,1,t,e)
    result=scan.screen({'PL':(actual,refs)},[])
    detail=result[result.index('## 重点复核事项') :].split('## 比较口径')[0]
    return actual,sold,count,warns,detail

def pct(a,b):
    return f'{(a/b-1):+.2%}' if b>0 else '基数非正'

def compare(y,a,b,sa,sb):
    def total(data,i,months=M):return math.fsum(data[N[i]][m] for m in months)
    def gap(i):return total(b,i)-total(a,i)
    lines=[f'## {y} 年与 {y-1} 年同比','','|项目（万元）|上年|本年|差额|同比|','|---|---:|---:|---:|---:|']
    for i in [3,0,1,2,13,11,12,15,16]:
        x,z=total(a,i),total(b,i)
        lines.append(f'|{N[i]}|{x:.2f}|{z:.2f}|{z-x:+.2f}|{pct(z,x)}|')
    if gap(16)>0:
        for q in range(4):
            ms=M[q*3:q*3+3]
            delta=total(b,16,ms)-total(a,16,ms)
            if delta<-.005:
                lines+=['',f'**全年净利润增长，但第{q+1}季度减少 {-delta:.2f} 万元。**']
    lines+=['','### 利润变动','',f'GOP 变化 {gap(13):+.2f}，扣除租金变化 {gap(11):+.2f}、折旧变化 {gap(12):+.2f}、税费变化 {gap(15):+.2f} 后，净利润变化 {gap(16):+.2f}。未解释差额 {gap(16)-gap(13)+gap(11)+gap(12)+gap(15):+.2f}。']
    if gap(13)>.005:lines.append(f'净利润增量占 GOP 增量的 {gap(16)/gap(13):.2%}。')
    lines+=['','|季度|上年净利|本年净利|净利同比|GOP变化|净利变化|净利降幅最大月份及金额|','|---|---:|---:|---:|---:|---:|---|']
    for q in range(4):
        months=M[3*q:3*q+3]
        x,z=total(a,16,months),total(b,16,months)
        v,m=min((b[N[16]][m]-a[N[16]][m],m) for m in months)
        note=f'{m}月 {v:+.2f}' if v<0 else '均未下降'
        lines.append(f'|Q{q+1}|{x:.2f}|{z:.2f}|{pct(z,x)}|{total(b,13,months)-total(a,13,months):+.2f}|{z-x:+.2f}|{note}|')
    lines+=['','### 净利下降月份的主要影响（万元）','']
    for m in M:
        diff=b[N[16]][m]-a[N[16]][m]
        if diff>=-.005:continue
        impacts=[((b[N[i]][m]-a[N[i]][m])*(1 if i<3 else -1),N[i]) for i in [0,1,2,4,5,6,7,8,9,11,12,15]]
        adverse=sorted(pair for pair in impacts if pair[0]<-.005)[:3]
        lines.append(f'- {m}月净利 {diff:+.2f}。主要拖累为'+'、'.join(f'{key} {v:+.2f}' for v,key in adverse)+f'。其余项目及差额合计 {diff-sum(v for v,key in adverse):+.2f}。')
    lines+=['','### 同比基数与费用复核','']
    for i in [0,1,2,4,5,6,7,8,9]:
        x,z=a[N[i]],b[N[i]]
        rates={m:z[m]/x[m]-1 for m in M if x[m]>0}
        if len(rates)<6:continue
        mid=median(rates.values())
        limit=max(.1,4.5*median(abs(v-mid) for v in rates.values()))
        out=[m for m,v in rates.items() if abs(v-mid)>limit]
        if out:
            lines.append(f'- {N[i]}全年变化 {gap(i):+.2f}，月同比中位数 {mid:+.1%}。请核对 '+ '、'.join(f'{m}月 {x[m]:.2f} → {z[m]:.2f}（{rates[m]:+.1%}）' for m in out)+'。')
    lower=[i for i in range(4,10) if gap(i)<-.005]
    if lower:
        lines.append('费用下降项目为'+'、'.join(N[i] for i in lower)+f'，合计减少 {-sum(gap(i) for i in lower):.2f}。请对照两年的高低值月份核查可持续性。')
    lines+=['','### 客房收入量价拆解（万元，估算）','','|月份|销量影响|房价影响|收入变化|量价反向且收入下降|','|---|---:|---:|---:|---|']
    for m in M:
        if m not in sa or m not in sb:continue
        x,z=a[N[0]][m],b[N[0]][m]
        volume=(sb[m]-sa[m])*x/sa[m]
        price=z-x-volume
        flag='需复核' if volume*price<0 and z<x else ''
        lines.append(f'|{m}月|{volume:+.2f}|{price:+.2f}|{z-x:+.2f}|{flag}|')
    return lines

def report(data):
    results={y:audit(y,g) for y,g in sorted(data.items())}
    lines=['# 多期经营复核｜单店月报','','金额为万元。各期只汇总本月列，累计列独立校验。','']
    for y,(a,s,count,w,d) in results.items():
        lines.append(f'- {y} 年复核 {count} 项，提示 {len(w)} 项。')
        lines.extend('  - '+v for v in w)
    lines+=['','若有差异，请先核实原表。以下按当月列试算。','']
    for y,(a,s,*_) in results.items():
        if y-1 in results:
            p,t=results[y-1][:2]
            lines+=compare(y,p,a,t,s)+['']
    for y,(_,_,_,_,detail) in results.items():
        lines+=[f'## {y} 年月报筛查','',detail.replace('## ','### ')]
    lines+=['## 方法与限制','月度偏离以各年内部中位数筛查，偏离额按未舍入基准计算。费用偏高通常压低利润，其他收入偏高则反向。同比偏离须超过10个百分点及4.5倍中位绝对偏差。','若未列可售间夜，则按客房收入除以 RevPAR 取整反推可售间夜。售出量按出租率推算，量价拆解按上年隐含房价先算销量影响，余额归房价。请用实际间夜确认。','优先向工程部索取集中维修结算单，向财务索取折旧、税费及非经常收入明细，向人事核实反向波动的工资计提。上述筛查不证明违规或损失。']
    return '\n'.join(lines)

if __name__=='__main__':
    try:print(report(read(sys.argv[1])))
    except (ValueError,IndexError,OSError,BadZipFile) as exc:sys.exit('请检查月报 ZIP。'+str(exc))
