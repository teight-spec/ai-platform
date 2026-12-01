# 数字周报：补表与交付

每天放表，周末交付。部门模板里只列出自己部门要用的来源；已有周报作者不需要改表格格式。

```sh
WEEK=2026-W38
D="$HOME/资材"
# 准备表格和可编辑结论，不是正式版
python3 /opt/company/kit/weekly.py prepare --dept-dir "$D" --week "$WEEK"
# 查看结论与数据来源；需要时编辑 结论.json
python3 /opt/company/kit/weekly.py review --dept-dir "$D" --week "$WEEK"
# 正式交付：把下面示例替换成 review 显示的 16 位编号
REF=0123456789abcdef
python3 /opt/company/kit/weekly.py render --dept-dir "$D" --week "$WEEK" --expect-review "$REF"
```

**如果有人补了表或修了数**：跑 `reconcile --dept-dir "$D" --week "$WEEK"`。它会列出哪张表新增、改版或移除，各文件当期有多少行，旧指标与试算新值有何不同。它不改任何部门文件；确认来源后重跑 `prepare` 和 `review`。已编辑的 `结论.json` 默认保留，索引式指标会更新数值，人工文字仍需检查。仅打开调试 PPT 用 `render --no-pdf`，不会交付或写历史。

**交付哪两份**：使用 render 输出的 `03_周报/<周次>/已交付/<预审编号>/` 内的 PDF 和 Excel。该目录是同一版，旁边有回执；旧周次目录下的 PDF 只是兼容副本，旁边的 Excel 可能属于下一版工作稿，不搭配发出。需要核对时运行：
```sh
python3 /opt/company/kit/weekly.py verify --dept-dir "$D" --week "$WEEK" --review-id "$REF"
```
同一版重跑会核对并重用，转换失败不会替换已有正式版。使用自定义配置时，`prepare`、`reconcile`、`render` 传相同的 `--config`。`review/reconcile/verify` 都支持 `--json`，可供助手使用。

旧周报可直接看，旧快照可预览。要正式重新导出没有输入清单的旧稿，请先 prepare。回执只检测误拿、误改，不证明上游数据正确，也不是电子签名。详细取舍见[设计记录](weekly-reconciliation-design.md)。
