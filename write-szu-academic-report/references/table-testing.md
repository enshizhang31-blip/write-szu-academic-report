# 学术三线表更新与测试结果

2026-11-26：默认数据表更新为学术三线表，顶底线1.5磅、栏目线0.75磅，白底黑字，五号宋体／Times New Roman、不加粗。表头、数字和短字段居中，说明文字列显式左对齐。表题上方居中、五号；表注仍小五。规范来源和完整调用见 references/tables.md。

## 本次真实验证

- 82项自动测试通过，耗时23.756秒；新增三线表、授权迁移、负面案例、默认样式等效判断和实际保存副本验收测试。
- 匿名示例在WPS 12.1.0.24034及Microsoft Word 16.0.20527.20192均为4页；两套共8张200 DPI页图均逐页查看。未发现裁切、断线、内容重叠或无故加粗。
- 表头、说明列对齐及三条主线符合规则；两层合并表头跨页重复，50条匿名记录连续，代码框保持独立。
- 两款软件实际保存重开后，段落文字、表格数量、表格配置和有效表格格式保持正确；标题编号稳定。
- 示例结构审计0错误；1条提示为“全新生成文档”的范围说明。已明确审查，verify退出0，双软件验收通过仅指本匿名示例。
- 起始模板在两款软件各2页，表格和页框已目视检查。每个软件5条图像风险均逐项确认是把独立页框当成表格的误报；模板仍是未填写起始稿，不宣称实验内容完成。

## 兼容处理和边界

首次沙箱内COM导出被Windows权限拒绝，随后使用获准的独立办公软件实例完成实际渲染；未关闭用户已有文档或改变全局设置。

WPS会补写中性默认表格样式和等效行边框，Word会省略默认左对齐；审计已按有效格式处理，额外竖线和冲突边框仍被检出。验证器要求含数据表的文档有真实保存重开副本，不能仅凭成功导出PDF验收。

自动线条检测仅作提示，不替代逐页审查。复杂浮动表、跨表头边界的纵向合并需人工重构；工具不自动生成“续表”题名。未对其他办公软件版本进行实测。

本次未修改任何原报告或已交付报告，也未上传GitHub。公开更新包只含技能、代码、规则、测试和匿名模板，不含原报告个人信息。

## 调用示例

```powershell
python scripts/report_tools.py tables work/report.docx --manifest work/regions.json --plan work/tables.json --output work/three-line.docx --manifest-out work/three-line-regions.json --json work/tables-result.json
python scripts/report_tools.py audit work/three-line.docx --manifest work/three-line-regions.json --json work/audit.json
python scripts/build_table_sample.py work/anonymous-sample.docx
```

使用tables前先prepare和profile，获取新副本哈希和表格标识；计划示例见references/tables.md。不要对已有报告使用--generated-all绕过保护。

## 既有文档兼容性补充（2026-11-26）

本地真实文档的11张数据表完成三线表迁移，WPS与Word实际导出均31页，文字、标题和媒体保留；此处只公开匿名统计。

Word保存时可能省略默认单倍行距XML，当前审计器会将缺省值报为 `table_line_spacing`。对该保存副本的11张数据表、214个内容段落进行Word原生核对，`LineSpacingRule=0`，实际仍为单倍行距。这是已知审计误报，本次发布未改写排版或审计逻辑；遇到此提示应在目标软件复核并保留原始结果，不能直接标记完整验收通过。

匿名示例通过不代表所有既有报告均已通过；原材料不完整、视觉风险待审或工具报错仍须分别披露。本次只发布技能、测试与匿名模板，不上传个人报告或截图。
