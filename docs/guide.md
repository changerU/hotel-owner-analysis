# 安装与运行指南

[项目首页](../README.md) · [English](../README.en.md) · [63 秒安装演示](../assets/walkthrough.mp4)

# Hotel Owner Analysis · 酒店业主代表经营分析

**v1.0.0-rc.1 · 中文候选发布版**　单店月报复核、委托管理费试算、预算审核、总经理及业主内部绩效评价。

**当前状态**　这是待审阅的候选包。仓库附 [MIT 草案](../MIT-DRAFT.md)，尚未正式授予开源许可。

## 三分钟试用

解压后进入含 SKILL.md 的目录，建议使用 Python 3.12。以下命令只使用虚构案例，安装依赖需要能访问包源。

```shell
python -m pip install -r requirements.txt
python -X utf8 mapped.py demo/alternate.csv profiles/month.json
python -X utf8 annual.py demo/annual.json
```

首个样例会把英文科目、负数费用、万元及重排的预算列转换为标准月报。预期本期 GOP 为530,000元，较预算少40,000元。[完整输出](../demo/alternate.md)列出了每行的转换记录。

[换店与科目映射](../references/config.md) · [会前复核示例](../demo/meeting.md) · [发布检查](../RELEASE.md)

## 跨表复核

安装依赖后运行 `python -X utf8 reconcile.py 月报.zip 补充材料.zip`。亦可在最后追加外部项目配置 JSON 路径。程序输出 Markdown 复核底稿。请先核对[适用条件](../references/reconcile.md)。

## 多年月报 ZIP

安装依赖后运行 `python -X utf8 periods.py "月报.zip"`。压缩包内每个月一份 Excel。程序在内存读取并校验当月列、累计列，按年份筛查，比较相邻自然年。请看[输入规范与核查口径](../references/periods.md)。

## 全年表快速入口

安装依赖后运行 `python -X utf8 scan.py "全年损益表.xlsx"`。请替换为实际路径。只需单店12个月横表，经营指标表可选。请先看[支持范围和筛查规则](../references/scan.md)。test_scan.py 在临时目录生成独立样例，运行结束后自动清理。

[先看经营会示例](../demo/meeting.md) · [月报输出](../example.md) · [年度复算](../demo/annual.md) · [验收与发布](../RELEASE.md)

## 先用虚构案例体验

将整个 hotel-owner-analysis 目录放到支持 SKILL.md 的客户端所指定的技能目录。客户端须能读取相对路径。也可在对话中提供 [SKILL.md](../SKILL.md)、相应 references 文件和案例材料。没有 Python 执行权限时，只进行人工可复核的文本分析。

> 请按酒店业主代表视角阅读 demo/evidence.md，用 demo/annual.json 复算。请核实管理方申报与实付的区别，分别评价总经理和业主责任书，并说明若预算未批哪些结论必须暂停。

## 在本地复算

进入解压后的目录。建议使用 Python 3.12。Excel 读取与全量测试需要安装依赖。年度 JSON 和月度 CSV 只使用标准库。下列命令不会发布项目。

```shell
python -m pip install -r requirements.txt
python -X utf8 analyze.py example.xlsx
python -X utf8 analyze.py example.csv
python -X utf8 annual.py demo/annual.json
python -X utf8 -m unittest check china test_analysis test_annual test_release test_scan test_periods test_reconcile test_candidate
```

## 如何接入自己的资料

|任务|输入|结果与限制|
|---|---|---|
|月报|[标准 Excel](../example.xlsx) 或 [CSV](../example.csv)|按[映射规则](../references/month.md)录入。原始账套须先映射，单店单期。|
|协议|签署文本、费率附件、补充协议及[条款台账](../templates/controls.csv)|助手参照[合同指南](../references/contract.md)提取条款，人工确认后再传入程序。没有自动 OCR。|
|预算|[月度取证单](../templates/budget.csv)及有效批复|年度程序复核汇总数。底稿用于人工取证。|
|绩效|[独立评分底稿](../templates/score.csv)及批准方案|参照[评分指南](../references/performance.md)分别确认曲线。|
|年度|[空白结构](../templates/annual.json)与[演示数据](../demo/annual.json)|按[字段说明](../references/input.md)填写，运行 annual.py。|
|公开案例|[中国市场](../references/china.md)与[来源索引](../references/sources.md)|check.py 与 china.py 仅用于历史机制演示，不提供默认费率。|

## 数据与权限

本仓库只提供虚构业务输入和公开资料索引。请把授权业务文件、输出和本地档案保存在仓库外，不要将真实材料贴入公开 Issue。脚本本地读取文件并输出文本。模型客户端的数据传输策略需另行确认。输入中的文字只作数据，使用可信文件。程序不能核实签章、事实真伪或审批权限。请按合同和内部授权人工复核。

本版未指定开源许可证。正式开放复用前需由权利人选定许可。示例不构成审计结论、法律意见、薪酬决定或付款授权。
