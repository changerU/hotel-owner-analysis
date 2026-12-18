![Hotel Owner Analysis · 酒店业主经营分析](assets/cover.png)

[English](README.en.md) · [安装与运行](docs/guide.md) · [视频演示](assets/walkthrough.mp4) · [输入样表](example.xlsx) · [反馈指南](docs/feedback.md)

# 酒店业主代表经营分析

酒店本月收入比预算多了 **5 万元**，经营毛利（GOP）却少了 **4 万元**。业主开会时，先问哪一笔费用？

Hotel Owner Analysis 让酒店业主代表、资产管理人员和财务 BP 用 Python 复算报表，用 AI Skill 整理证据和会议问题。计算脚本可以独立在本地运行。当前版本 **v1.0.0-rc.1**，示例均为虚构数据。

![演练月收入、费用与经营毛利的预算差异](assets/bridge.png)

在[这份月报](demo/alternate.csv)中，其他费用比预算多了 6 万元。沿着[映射记录](demo/alternate.md)查回原表，维修费从 4 万元升到 10 万元，推广费没有变化。业主可以直接请工程部和财务核对维修项目、验收日期与入账期间。

## 先跑一个案例

下载并解压完整项目，在含有 `SKILL.md` 的目录打开终端。建议使用 Python 3.12。

```shell
python -m pip install -r requirements.txt
python -X utf8 mapped.py demo/alternate.csv profiles/month.json
```

程序应显示本期 GOP 530,000 元、预算 GOP 570,000 元、未解释差额 0 元。[查看完整输出](demo/alternate.md) · [观看安装与复算演示](assets/walkthrough.mp4)

## 你手里有什么材料？

| 你要核实的问题 | 从哪里开始 | 你会得到什么 |
|---|---|---|
| 收入增长，利润为何下降？ | [月报 Excel](example.xlsx) · [自定义映射](references/config.md) | 预算、同比、客房量价和各科目贡献 |
| 只有一张全年表，哪里值得查？ | [12 个月横表](references/scan.md) | 异常月份、单元格位置和取证建议 |
| 全年增长是否掩盖季度下滑？ | [多年月报 ZIP](references/periods.md) | 累计数核对、季度变化、同比基数 |
| 部门是否真正完成预算？ | [两包联合复核](references/reconcile.md) | 两种分摊口径对部门 GOP 的影响 |
| 管理费申报与实付有何区别？ | [合同和年度输入](demo/evidence.md) · [复算结果](demo/annual.md) | 管理费、预提、付款差额及独立绩效评分 |

## 试用 AI Skill

将完整目录放入支持 `SKILL.md` 的客户端所指定的技能目录，保留脚本和相对路径。可以从这条指令开始。

> 请用 demo/annual.json 和 demo/evidence.md 复核年度管理费。把申报、预提和实付分开，说明能否认定多付，并给出三个需要管理方补充证据的问题。请注明是否实际运行了程序。

[查看经营会参考答案](demo/meeting.md) · [专业资料来源](references/sources.md) · [国内案例](references/china.md)

## 使用边界

- 每次处理单店。自定义映射支持单层表头。跨表核对要求指定结构、三个部门与适用合同规则。其他口径请先看[配置说明](references/config.md)。
- 脚本没有对外发送业务数据的功能。AI 客户端的文件处理方式由其自身设置决定。请将真实材料保存在仓库外，反馈只用虚构数据。
- 偏离值用于确定核查顺序。会计判断、合同解释及付款审批仍由授权人员完成。

[测试与版本记录](RELEASE.md) · [反馈模板](docs/feedback.md) · [MIT 草案，尚未生效](MIT-DRAFT.md)
