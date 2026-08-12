# SH-IC产业人才供需匹配预测分析模型

面向上海集成电路产业与高校人才培养的公开数据分析 Demo。项目把高校课程、培养方案、岗位能力标准、公开招聘文本和区域产业信号映射到统一技能空间，输出供需匹配度、结构偏离度、技能缺口指数、岗位缺口指数、专业预警指数和区域吸纳指数。

当前版本是可解释的研究原型，不是生产级招聘预测系统，也不把公开网页样本解释为真实招聘总量或绝对岗位缺口人数。

## 在线查看

- [静态 Dashboard](https://re20cboy.github.io/SH-IC-Talent-Supply-Demand-Matching/outputs/demo_report.html)
- [课题研究报告](上海集成电路人才供需匹配预测模型Demo课题报告.docx)
- [数据质量说明](outputs/data_quality.md)

GitHub Pages 首次启用后可能需要几分钟才能访问。Dashboard 不依赖后端服务或外部 CDN，也可以下载后直接打开 `dashboard.html`。

## 当前演示快照

- 24 个公开来源
- 10 个上海高校专业或培养项目
- 103 条课程/培养方向线索
- 34 条公开招聘岗位样本
- 55 个集成电路技能节点
- 6 类岗位方向
- 60 组专业-岗位指标

以上是仓库内演示快照的规模。全新运行会重新访问公开来源，页面内容、可访问性和抽取数量可能变化；离线 `--skip-fetch` 模式只使用配置中的公开证据提示，样本量会更少。详细口径、抓取状态和限制见 `outputs/data_quality.md`。

## 快速开始

建议使用 Python 3.10 或更高版本。

```bash
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
python scripts/run_demo.py
```

运行成功后：

- 打开 `outputs/demo_report.html` 查看 Dashboard；
- 打开 `outputs/talent_supply_demand_demo.xlsx` 查看完整数据底表；
- 查看 `outputs/data_quality.md` 了解来源状态和可信度。

网络不稳定但本地已经有缓存时，可以运行：

```bash
python scripts/run_demo.py --skip-fetch
```

生成 Word 课题报告：

```bash
python scripts/build_research_report.py
```

macOS 本地副本还提供 `一键生成Demo.app` 和 `打开Dashboard.app`。这两个 `.app` 属于本地打包产物，因此不纳入开源仓库；仓库保留了可移植的 `scripts/launch_generate.sh` 和 `scripts/launch_open_dashboard.sh`，其他用户也可直接使用上面的跨平台命令。

## 模型流程

1. 抓取并解析公开 HTML、PDF 和本地 Word 需求摘要。
2. 通过技能词表别名匹配与字符 n-gram TF-IDF 检索生成技能证据。
3. 聚合课程证据，形成专业-技能供给矩阵 `P[p,k]`。
4. 融合岗位能力标准与公开招聘样本，形成岗位-技能需求矩阵 `R[r,k]`。
5. 结合需求热度 `D` 和区域吸纳信号 `A`，计算匹配、偏离、缺口和预警指标。
6. 导出 CSV、Excel、静态 HTML Dashboard 和 Word 课题报告。

需求侧独立于具体学校构建。系统不会用“上海师范大学芯片设计”去搜索需求；它先为六类产业岗位形成通用需求画像，再把每个学校的供给向量逐一与岗位需求向量比较。

## 目录结构

```text
config/                  公开来源配置与技能词表
data/processed/          本地生成的聚合数据和指标矩阵（运行后产生）
scripts/run_demo.py      数据抓取、清洗、匹配、计算与导出
scripts/build_research_report.py
                         Word 报告和研究图表生成器
assets/                  模型结构图与报告可视化
outputs/demo_report.html 静态 Dashboard
outputs/data_quality.md  数据质量与解释边界
```

## 数据与版权边界

仓库不分发第三方网页/PDF原文缓存、本地需求 Word、包含长段网页正文的岗位明细、招聘联系信息和完整 Excel 底表。`config/sources.json` 保留公开 URL 与用途，运行脚本会在本地重新抓取；抓取和使用数据时请遵守来源网站条款、robots 规则和适用法律。

仓库内聚合 CSV 与指标结果用于研究演示。来源页面可能更新、下线或限制访问，因此结果应被视为特定运行时点的公开证据快照。

## 指标边界

- `供需匹配度`：专业供给技能向量与岗位需求技能向量的余弦相似度。
- `结构偏离度`：专业供给结构与总体需求结构的 Jensen-Shannon 距离。
- `技能缺口指数`：岗位高权重技能尚未被公开课程证据覆盖的程度。
- `岗位缺口指数`：预测需求热度与供给匹配能力之间的相对风险指数。
- `专业预警指数`：匹配不足、结构偏离、技能缺口和低区域吸纳风险的加权结果。
- `区域吸纳指数`：产业集聚、岗位信号和薪资可得性的公开信息综合分。

这些指标适合比较、排序、定位数据缺口和课程建设方向，不适合作为招生规模、就业质量或企业招聘总量的唯一决策依据。

## 贡献

欢迎通过 Issue 提交新的公开来源、数据质量问题、技能词表修订或模型改进建议。代码采用 MIT License；第三方数据和文档仍受各自来源条款约束。
