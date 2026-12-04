# 技能总目录

处理 Excel / Word / PPT / PDF 之前只读本文件，再只读下表对应的那一个 SKILL.md。references 只在那份 SKILL 点名、并且这一步用得到时再读。部门 `~/<部门>/04_技能/` 与本目录冲突时，以部门技能为准（`dept.py start` 会列出）。

| 任务 | 文件 |
|---|---|
| 整理、清洗、汇总、出图、出 Excel | `/opt/company/skills/公司-数据处理与出图/SKILL.md` |
| 周报 | `/opt/company/skills/公司-周报PPT/SKILL.md` |
| 口径、部门说明、配方 | `/opt/company/skills/公司-部门说明与配方/SKILL.md` |
| 改公式、改格式、在原文件上插行插列、公式检查 | `/opt/company/skills/minimax-xlsx/SKILL.md` |
| 专题汇报或周报的 PPT | `/opt/company/skills/pptx-generator/SKILL.md` |
| 新建或修改 Word | `/opt/company/skills/doc/SKILL.md` |
| 读 PDF、抽表、合并拆分、生成 PDF | `/opt/company/skills/pdf/SKILL.md` |

工具在 `/opt/company/kit/`，直接调用，不要复制改写。看表用 `peek.py`。交付用 `policy_check.py --apply <输出目录>`。

公司终端与技能原文冲突时，以下面为准：

- 不要装软件。守护进程会终止直接执行的安装命令。缺了哪个命令，就告诉用户缺什么。
- 技能里的 `scripts/` 指 `/opt/company/skills/<技能名>/scripts/`，该目录只读。临时文件用 `mktemp -d`。
- 文件写到系统提示词里的部门输出目录，不要写技能示例里的 `output/`、`slides/output/`、`tmp/docs/`。
- 颜色只使用 `/opt/company/kit/theme.json`。`charts.py` 和数字周报已经套用这份配色。
- PPT 和 Word 的中文字体写 Microsoft YaHei。转 PDF 时终端没有这个字体，会换成文泉驿正黑。
- 做 PPT 时直接问汇报对象、页数和重点。不要用 react-icons 或 sharp，不要派 subagents。
- 扫描版 PDF 没有文字识别。告诉用户无法自动读取，请对方给电子版。
- 金额或数量是文本时，转不成数字的值单独列出来，不要丢掉，也不要自行填补缺失值。要改 .xls 时另存 .xlsx，原文件不动。
