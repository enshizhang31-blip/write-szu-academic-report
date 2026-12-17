# 评分、语言、模拟审阅及学术绘图

从用户提供的任务书提取评分项和分值，按明确权重安排论述深度。未给分值时留空，公共分值不拆分重复计入。由助手整理项目，不让用户手工编码。项目也可以通过深大研写的「项目 → 备份当前项目」获得。网页系统单独提供，以下命令可独立运行。

```json
{
  "title":"方法比较",
  "sections":[{"title":"实验结果","level":1,"text":"此处使用实际报告正文。"}],
  "rubric":[{"task":"对照实验","section":0,"points":20,"keywords":"条件,基线","evidence":""}]
}
```

section 从 0 起，未分配填 -1。无分值可省略 points。keywords 只用于定位，evidence 记录已读依据的相对位置。标题层级不得跳级。长文先按实际正文分节并核对与原文一致。所有输出用新路径，成功返回 0，错误返回 2。

```sh
python scripts/report_tools.py rubric project.json --output coverage.json
python scripts/report_tools.py language project.json --output language.json
python scripts/report_tools.py review project.json --output review.json
python scripts/report_tools.py charts chart.json --output plot.png
```

- rubric 的 focus 给出按明确分值排序的评分项索引。按原文逐项核对，并将未覆盖的高权重问题优先加入写作计划。已对应仅表示章节非空、指定词出现且填了依据。不能把 covered 当成预测得分。
- language 标出空泛、重复、过长的语句及因果或统计措辞。逐处结合语境改写，用具体观察替换套话。保留术语、数字、否定、引用和不确定性，跳过受保护原文、代码和引文。严禁机械替换或捏造结果。
- review 是模拟教师审阅的第一步。再逐项追问学生是否回答了题目、证据可否复核、比较条件是否公平、结论有何边界。意见给出章节、原句、影响、最小修正与复查方法。只在授权修订时修改，再运行检查。没有规则命中不能宣称通过。
- charts 依赖 matplotlib 3.6+ 和中文字体。使用真实 CSV、工作表或日志中核对过的数据。下面示意 chart.json 的结构，禁止将示意数值当成实验记录。导出 300 DPI PNG 或 SVG。图题在图下居中，正文说明观察与局限。保留来源与单位，核对导出后的标注、刻度和数据点。

```json
{"title":"演示曲线","source":"示意数据","type":"line","y":"时间（秒）","data":"批量,方法A,方法B\n1,3,4\n2,5,6"}
```

支持 line、scatter 和 bar。首列为横轴，后续最多 6 列为数值系列。折线与散点横轴为数值。按输入顺序绘图，不平滑、不插值、不补缺失数据。返回 data_sha256 用于绑定原始输入。
