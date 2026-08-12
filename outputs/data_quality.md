# 数据质量说明

## 本次 demo 口径

- 版本：v0.3 开源数据增强 + 向量检索匹配版。
- 范围：上师大 + 上海集成电路产业；横向参照若干上海高校公开培养方案/课程页，并引入公开招聘页岗位样本。
- 数据策略：优先自动采集公开网页、PDF、公开招聘信息和高校公开课程信息，不以外部单位人工填表为前提。
- 预测：使用公开招聘样本热度、公开产业增长信号和岗位方向修正因子构造情景基线。
- 技能匹配：融合显式技能词命中和字符 n-gram TF-IDF 向量检索；当前环境未安装深度神经网络 embedding 依赖。
- 限制：未获得真实招生、毕业、就业、留沪、企业招聘人数，因此不输出真实岗位缺口人数。
- 增长信号：检测到20%左右产业增速规划/公开表述，按20%情景增长处理

## 来源抓取状态

| 来源 | 类型 | 状态 | 可信度 | 抽取字符数 | URL/路径 | 备注 |
|---|---:|---:|---:|---:|---|---|
| 国家人才供需适配模型需求文档 | local_docx | ok | high/90 | 472 | 国家人才供需适配模型.docx |  |
| 上海师范大学与上海华力集成电路制造有限公司签署产学研合作框架协议 | school_page | ok | medium/70 | 1655 | https://jwc.shnu.edu.cn/75/28/c17153a816424/page.htm |  |
| 集成电路产业人才岗位能力要求 | standard_pdf | ok | high/90 | 27217 | https://www.miitec.cn/cms_files/filemanager/839957490/attach/20259/D00700E32BAD45C26882EE224A57E05D.pdf?fileName=%E9%9B%86%E6%88%90%E7%94%B5%E8%B7%AF%E4%BA%A7%E4%B8%9A%E4%BA%BA%E6%89%8D%E5%B2%97%E4%BD%8D%E8%83%BD%E5%8A%9B%E8%A6%81%E6%B1%82.pdf |  |
| 上海市先进制造业发展“十四五”规划 | industry_page | ok | high/90 | 25396 | https://www.shanghaiinvest.com/cn/viewfile.php?id=16449 |  |
| 上海市战略性新兴产业和先导产业发展“十四五”规划 | industry_page | ok | high/90 | 17384 | https://czj.sh.gov.cn/zys_8908/zt/rmzt/dbzx/zczx/xgzc/20210730/6d19d2137d394a569fbb17fd22b89a57.html |  |
| 2025年上海电子信息产业领域十件大事 | industry_page | ok | high/90 | 2230 | https://sheitc.sh.gov.cn/dsxxjyzl/20260204/35ee9e126da84cfe8457a356acea0711.html |  |
| 浦东集成电路产业规模公开报道 | industry_page | ok | high/90 | 774 | https://www.news.cn/local/20250108/0d19e3a67da7409194fc3b3f8438db64/c.html |  |
| Job-SDF 数据集主页 | job_dataset_page | ok | medium/75 | 1824 | https://job-sdf.github.io/ |  |
| Job-SDF benchmark GitHub | job_dataset_page | ok | medium/75 | 6498 | https://raw.githubusercontent.com/Job-SDF/benchmark/main/README.md |  |
| 海聚英才：沪上集成电路企业招聘汇总 | job_page | ok | medium/70 | 2009 | https://www.sh-italent.com/Article/202010/202010120001.shtml |  |
| 上海华力2026届校园招聘公开信息 | job_page | ok | medium/70 | 202 | https://career.hit.edu.cn/zhxy-xszyfzpt/zpxx/zczphxq?id=MjhmYWIzZGY1ZDEwNDg5MWExN2IwNjYyYWM2OTljNjc%3D |  |
| 中芯国际校园招聘公开信息 | job_page | ok | medium/70 | 2967 | https://radio.seu.edu.cn/2022/1102/c19216a425650/pagem.htm |  |
| 上海兆芯2026校园招聘岗位 | job_page | ok | medium/70 | 179 | https://campus.51job.com/zhaoxin2026/job.html |  |
| 灿芯半导体校园招聘 | job_page | ok | medium/70 | 5868 | https://www.britesemi.com/Join_Us/Campus_Recruitment.jsp |  |
| 智原科技校园招聘岗位 | job_page | ok | medium/70 | 1198 | https://www.faraday-tech.com/cn/main/job/suzhou/school |  |
| 上海交通大学微电子科学与工程人才培养计划说明 | school_page | ok | high/90 | 7021 | https://icisee.sjtu.edu.cn/benkesheng-pyjh/820.html |  |
| 上海工程技术大学微电子封装现代产业学院公开信息 | school_page | ok | medium/70 | 11397 | https://www.sues.edu.cn/52/ef/c17469a283375/page.htm |  |
| 上海理工大学集成电路科学与工程研究生微专业 | school_page | ok | medium/70 | 1433 | https://oece.usst.edu.cn/2025/0523/c9135a341949/page.htm |  |
| 东华大学集成电路技术微专业招生简章 | school_page | ok | medium/70 | 2319 | https://jw.dhu.edu.cn/2025/1014/c22080a366894/page.htm |  |
| 同济大学国家卓越工程师学院集成电路方向 | school_page | ok | medium/70 | 1782 | https://ncee.tongji.edu.cn/rcpy/rcpyly1/jcdl.htm |  |
| 复旦大学集成电路与微纳电子创新学院本科生学习手册（2024版） | school_pdf | ok | high/90 | 36955 | https://jwc.fudan.edu.cn/_upload/article/files/d4/56/707002a8413b8a3cc690244c1118/7ce2563d-ca6d-43a1-8bc6-9c7910041950.pdf |  |
| 华东师范大学集成电路科学与工程微专业2025年招生简章 | school_page | ok | high/90 | 3701 | https://ieeic.ecnu.edu.cn/c7/b4/c50822a706484/page.htm |  |
| 上海电力大学集成电路设计与集成系统专业介绍 | school_page | ok | high/90 | 2725 | https://dxxy.shiep.edu.cn/f1/86/c5183a258438/page.htm |  |
| 上海大学微电子科学与工程专业介绍 | school_page | ok | medium/70 | 896 | https://sme.shu.edu.cn/info/1025/1567.htm |  |

## 输出文件

- HTML报告：`outputs/demo_report.html`
- Excel底表：`outputs/talent_supply_demand_demo.xlsx`

## 结构化表检查

- `sources`：24 行，13 列
- `raw_text_samples`：24 行，2 列
- `schools`：10 行，4 列
- `programs`：10 行，10 列
- `courses`：103 行，9 列
- `jobs`：40 行，18 列
- `public_job_samples`：34 行，16 列
- `job_skill_mentions`：210 行，11 列
- `skill_match_audit`：810 行，12 列
- `skills`：55 行，5 列
- `role_skill_matrix`：115 行，10 列
- `program_skill_matrix`：550 行，8 列
- `course_skill_matrix`：629 行，12 列
- `forecast`：6 行，10 列
- `role_demand_heat`：6 行，7 列
- `skill_demand_heat`：29 行，5 列
- `metrics`：60 行，14 列
- `match_heatmap`：10 行，8 列
- `skill_gap_top10`：10 行，8 列
- `regional_absorption`：6 行，6 列
- `method_notes`：10 行，2 列

## 后续接入真实数据后应替换/新增

- 高校：继续自动抓取就业质量报告、招生计划、课程大纲全文；人工数据作为后续增强，不作为当前前置条件。
- 产业：继续扩展企业官网、校园招聘页、政府招聘专场和公开招聘页，形成季度级岗位样本库。
- 模型：公开样本量足够后，用岗位时间序列替代情景增长因子；获得真实供给人数后再把岗位缺口指数升级为人数缺口。