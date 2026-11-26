# 测试结果

2026-11-26发布检查：82项自动测试通过（27.841秒），技能校验器通过。测试涵盖三级标题、公式与题注、三线表、保护清单、受控布局转换及WPS／Word验证流程。

三线表匿名样例此前在WPS 12.1.0.24034和Microsoft Word 16.0.20527.20192各导出4页，完成逐页检查及保存重开验证；本次未重复运行该实机样例。起始模板与示例均为匿名文件。

## 已知限制

Word保存部分既有文档时省略默认单倍行距XML，当前审计器会误报 `table_line_spacing`。最近一次本地复核中，11张数据表的214个内容段落经Word原生接口确认均为单倍行距；原始审计错误仍保留。遇到此提示需实机复核，不可直接将完整验收标为通过。本次只发布现有功能，未修改该审计逻辑。

自动图像诊断只提供提示，不能代替逐页审查；材料缺失、待审风险和缺少目标软件实测均不能视为完整验收通过。

完整范围见[三线表测试记录](write-szu-academic-report/references/table-testing.md)。公开仓库不含真实报告、个人信息、截图或本机渲染文件。

复现自动测试：

```sh
python -m pip install -r requirements.txt
python -m unittest discover -s write-szu-academic-report/scripts -p "test_*.py" -v
```
