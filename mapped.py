"""Explicit, auditable row mapping for single-month flat tables."""
from pathlib import Path
from decimal import Decimal as D
from zipfile import BadZipFile
import csv,sys
from annual import load, need
import analyze

def flat(path,sheet=None):
    if path.suffix.lower()=='.csv':
        with path.open(encoding='utf-8-sig',newline='') as stream:return list(csv.reader(stream))
    need(path.suffix.lower()=='.xlsx','请使用 XLSX 或 UTF-8 CSV')
    from openpyxl import load_workbook
    book=load_workbook(path,read_only=True,data_only=False)
    try:
        need(sheet or len(book.sheetnames)==1,'多工作表须配置工作表名')
        return list(book[sheet or book.sheetnames[0]].values)
    finally:book.close()

def convert(rows,c):
    unit=c['单位']
    need(unit in ('元','万元') and c['费用符号'] in ('正','负'),'确认单位和费用符号')
    n=c['表头行']
    need(type(n)==int and 0<n<=len(rows),'表头行超出范围')
    heads=[str(x).strip() for x in rows[n-1]]
    columns=c['列']
    need(len(columns)==len(set(columns))==4 and all(heads.count(x)==1 for x in columns),'需要四个唯一的来源列')
    indexes=[heads.index(x) for x in columns]
    mapping=c.get('映射',{})
    ignored=set(c.get('排除',[]))
    need(not ignored.intersection(mapping) and set(mapping.values())<=set(analyze.KEYS),'排除冲突或未知目标科目')
    groups={key:[] for key in analyze.KEYS}
    seen=set()
    trail=[]
    for i,r in enumerate(rows[n:],n+1):
        name,*vs=[r[j] if j<len(r) else None for j in indexes]
        label=str(name or '').strip()
        if not label and all(x in (None,'') for x in vs):continue
        if label in ignored:
            trail.append(f'|{i}|{label}|明确排除|')
            continue
        need(label and label not in seen,f'第{i}行无名称或重复科目 {label}')
        seen.add(label)
        key=mapping.get(label,label)
        need(key in groups,f'第{i}行待映射 {label}')
        need(not groups[key] or key in analyze.KEYS[2:10],f'{key} 不允许汇总')
        scale=1 if key in analyze.KEYS[:2] or unit=='元' else 10000
        if c['费用符号']=='负' and key in analyze.KEYS[5:10]:scale=-scale
        values=[]
        for raw in vs:
            if raw in ('',None):
                values.append(None)
                continue
            try:
                x=D(str(raw))
                need(x.is_finite() and abs(x)<=10**15,'数值越界')
                values.append(x*scale)
            except ArithmeticError:raise ValueError(f'第{i}行请提供纯数值，先将公式转为值')
        groups[key].append(values)
        trail.append(f'|{i}|{label}|{key} × {scale}|')
    need(set(mapping)<=seen,'映射配置存在未出现的源科目，请核对版本')
    table=[analyze.HEAD]
    for key,group in groups.items():
        need(group,'缺少 '+key)
        table.append([key]+[sum(items) if None not in items else None for items in zip(*group)])
    return table,trail

def report(path,c):
    table,trail=convert(flat(path,c.get('工作表')),c)
    title=f"# {c['酒店']} · {c['期间']}｜经营会议复核"
    body=analyze.report(table).replace('# 单店经营复核',title,1)
    return body+'\n\n## 映射记录\n\n|源行|源科目|处理|\n|---|---|---|\n'+'\n'.join(trail)

if __name__=='__main__':
    try:print(report(Path(sys.argv[1]),load(sys.argv[2])))
    except (ValueError,IndexError,KeyError,TypeError,OSError,ArithmeticError,BadZipFile) as exc:
        sys.exit('请核对表头、映射和数值 '+str(exc))
