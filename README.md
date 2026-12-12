# Evidence-bound Slides 2.0.0

一个让 Agent 根据真实科研材料创建、修改和迁移学术演示稿的文本 Skill。核心是把页级证据、讲稿、模板和最终文件放在同一条可核查流程中。由 Agent 决定哪些主张有证据支持，脚本负责落地为原生 PPTX、定位修改、逐页记录、导出与核查。

- [Agent 入口](SKILL.md) · [输入接口](references/interface.md) · [内容取舍](references/method.md)
- [对照实验与边界](EVALUATION.md) · [调研来源](references/research.md) · [作品说明](SUBMISSION.md)

## 环境

Python 3.10 以上，安装本目录 requirements.txt。推荐 Linux 上的 LibreOffice Impress、Poppler 工具 pdftotext、pdftoppm、pdfinfo 和 fontconfig。安装模板要求的字体，中文示例使用 Noto Sans CJK SC。没有 Poppler 时可用安装了 fitz 兼容入口的 PyMuPDF 读取和栅格化真实 PDF。Office 转 PDF 仍需真实渲染器。可选 jsonschema 用于正式 JSON Schema 验证。运行时优先使用组织方已有环境，禁止依赖个人账户、外部模型或私有文件。

```bash
python -m pip install -r requirements.txt
python examples/roundtrip.py --out /tmp/slides-roundtrip
python scripts/selfcheck.py --out /tmp/slides-selfcheck
```

两个命令均使用独立空目录。第一个创建示例输入和含母版的模板，生成两页、局部编辑、原生迁移并运行负例。示例中的虚构计时为 15.40 和 12.20 ms，仅用于演示。查看 create/presentation.pptx、create/preview/presentation.pdf、create/content-map.json、edit/change-log.json、adapt/visual-review.json 和 roundtrip-checks.json。没有真实审阅时 result.json 保持 partial。第二个命令覆盖四页综合示例、图、表、原生备注、版本和渲染等行为。均不使用正式测试题。

## 用一篇论文运行

保留原始 case.json、任务单、论文和模板。给 Agent 加载本目录并指定目标听众与时长，按任务用实际文件编写 brief.json。示例命令在 Skill 根目录执行。

```bash
python scripts/talk.py prep --case /input/case.json --work /app/work --out /app/output
python scripts/talk.py run --plan /app/work/brief.json
```

按照 SKILL.md 逐页审核呈现和证据后，填写 visual-review.json，并用 talk.py finish 保存最终契约结果。独立运行时三个命令都接受 --case、--work、--out。总页数取任务值，没有隐含的十页限制。材料多时先保留完整可用的初版，再做定点修订。全源迁移需要核对全部原对象和讲稿。若页数和信息量冲突，记录冲突和已保留内容。

## 使用边界

支持标准 PPTX。公式可用原有原生对象、可编辑富文本或明确注明来源的原图。复杂公式、链接图表、嵌入应用、动画与字体替换需要逐项复核。数字定位依赖正确提取和选择原文，机器不能证明选中的单位、实验或结论合适。缺原图、无数据、无权限或无渲染工具时报告实际完成度。所有文件都在本地处理。源码按 [MIT](LICENSE) 提供，使用者须自行确认输入材料的使用许可。
