# 数据与使用接口

所有 JSON 使用 UTF-8。学号、电话为字符串，不执行其中的代码。Word 正文使用纯文本与下列结构化块；不要写 LaTeX 源码。

`project.json` 的顶层字段：

| 对象 | 内容 |
| --- | --- |
| schema_version | 整数 1 |
| project | title、level、type、discipline_primary、discipline_secondary、college、major_class、apply_date、start_month、end_month、summary，均为字符串 |
| leader | name、student_id、phone、gender、ethnicity、birth_month，均为字符串 |
| advisors | 人员数组；每人 name、unit、title、phone，均为字符串；原表显示姓名与电话，单位与职称留作资料核对 |
| members | 包含负责人的数组；每人 name、student_id、major_class、college、role，均为字符串；学号不可重复 |
| background | leader_experience、advisor_projects、advisor_support，三项字符串，分别对应原表三项科研／支持栏 |
| budget | total、first_stage、second_stage 金额，以及 items 明细数组 |

申请日期 `YYYY-MM-DD`，其他年月 `YYYY-MM`，显示时沿用原件简洁点号写法。summary 和三项 background 用两个换行分段。

预算金额为非负数或十进制字符串，最多两位小数。每条 items 含 category、name、purpose、amount、first_stage、second_stage。category 为 business、equipment、trial、materials。business 的 name 只能是原表五项：计算、分析、测试费；能源动力费；会议、差旅费；文献检索费；论文出版费。其余三类各一条。不要重复填父级小计；同一科目多笔先合并。科目、预算和各阶段合计必须一致，非零明细须有用途。

七节文件为 `01-purpose.json` 至 `07-foundation.json`（中间名称见 init 生成的文件），每节是块数组：

```json
[
  {"type":"paragraph","text":"普通正文。可用 **加粗提示**，仍继承原段落格式。"},
  {"type":"heading","text":"1. 段内小标题"},
  {"type":"image","path":"figures/route.png","width_cm":14,"caption":"技术路线"},
  {"type":"table","caption":"验证任务","headers":["任务","证据"],"rows":[["流程验证","执行记录"]]},
  {"type":"equation","text":"R=C/N"}
]
```

图片必须位于项目内部，使用 PNG/JPEG；宽 1–15.5cm，过高时 Word 插图阶段等比限制到 480pt，随后须目视检查。caption 由工具顺序加“图 N”或“表 N”，正文引用编号由作者核对。表格不超过六列，每行与表头等宽，单元格为字符串。公式使用 Word UnicodeMath 线性输入，由 Word 转为原生公式，不是 LaTeX；复杂公式可在生成 DOCX 中由 Word 专门编辑并重新导出复核。

`references.json` 为已核验的真实参考文献字符串数组，按 [1]、[2]… 附在正文末尾；正文引用相应编号。不得编造来源。

`writing-rules.json` 控制八个主要部分及三项 background 的实验室范围；lab-standard 在正式检查中执行，layout-demo 仅限明确标注虚构的排版样例。详见写法指南。注：自动检查不判断事实真假和论证质量，仍需人工审阅。

命令：`init 新目录` 创建独立数据项目；`check 项目目录` 做数据检查；`build 项目目录` 通过 Word 导出草稿；`check 项目目录 --final` 先做严格检查，再原生导出。输出在 build；不覆盖已有非空目录，不改原件。

Windows + Microsoft Word 是自动导出的必要条件，WPS、网页版 Office、LibreOffice 不能作为本路线的等价替代。其他系统可准备资料，最终由安装 Word 的 Windows 机器导出。Python 工具不需要 pip 包；维护者的 PDF 验证可使用 pdfplumber 和渲染工具。
