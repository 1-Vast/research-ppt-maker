---
name: research-ppt-maker
description: Research and build editable research PowerPoint decks from a DOI, paper title, PDF, project description, or existing PPTX. Use for 论文直观讲解、科研PPT、组会汇报、项目介绍、PPT补全与美化. Choose the structure by paper type and explain mechanisms, training and evidence from sources. Exclude speech-script-only and document-writing tasks.
---

# Research PPT Maker · 科研 PPT 制作

## 确定范围

- 区分新建、补全、局部修改和整体重构。原稿是修改对象时，在用户指定的 PPTX 上编辑，保留范围外页面、母版、备注和可编辑对象。按 [改稿闸门](references/revision-gate.md) 验收，原件保留，默认另存完成版。
- 根据 DOI、题名、PDF 或可理解的项目说明自行检索并制作。优先解决会改变论文身份、关键结论或交付范围的不确定性。已有稿件沿用原语言，新稿默认使用用户请求语言，受众按具备专业背景、尚未读过材料的同行处理。
- 新建论文汇报默认 `paper-only`。明确要求展示个人研究时，按 [项目汇报](references/project-progress-mode.md) 选择 `paper-plus-project` 或 `project-only`，使用真实记录并独立安排篇幅。用户明确要求时才展开未来计划。多篇论文默认逐篇讲解，跨论文比较或综合结尾由用户明确授权。保留单篇内部的前作、基线和消融。
- 参考 PPT 用于判断呈现方式和阅读难点。用户指定模板时，先看渲染并按模板制作。对附件中引用的意见和案例，核对其依据，按本次用户要求确定用途。

## 从理解到构建

1. **核对科学内容。** 按 [论文分析](references/paper-research-and-explanation.md) 确认版本、任务、真实观测、直接前作、实质缺口、核心改变和证据。方法拆到输入、计算、参数、监督、推理时可用信息、输出及作用，核查公式和创新归属。实证结论对应具体协议、指标、对照和边界。理论用条件和论证，综述区分作者的框架与引用研究。按 [讲解工作流](references/teaching-first-workflow.md) 选择叙事。
2. **规划听众的理解顺序。** 新建或重构时记录逐页问题、前置知识、听众应获得的理解与来源。按 [组会规范](references/journal-club-density-and-figures.md) 分配篇幅。论文封面放原文首页截图，原始方法总图先建立完整数据流，再放大关键计算。任务、训练或实验关系复杂时，按 [讲解契约](references/explanation-contracts.md) 连接架构、任务读出、训练产物与评价；讲明预测单位、真实监督及对照改变的变量。听众容易混淆两种做法时，采用[同一算例的两条路径](references/teaching-first-workflow.md#用同一输入讲清一处区别)。让听众先预测，再看到改变发生在哪一步、如何传到结果，以及何时不成立。需要现场停顿或平均值掩盖组间反转时，用[分步揭示或逐组差值](references/deck-spec.md#先猜再揭示与逐组差值)保留同一组输入及参照。只修少量文字或版式时，按具体反馈记录验收。
3. **建立规格并审校。** 用 [页面规格](references/deck-spec.md) 的 `research` 和 `slides[].science` 连接来源、模块、任务、训练与实验，复用同一份规格生成图表和派生数值。按 [中文表达](references/chinese-paper-explanation.md) 复写投影文案，定义符号并区分实测、预测与示意。在构建前运行故事板与规格检查，人工回查证据和解释是否完整。科学关键信息缺失时缩小主张或补足来源。
4. **制作可编辑 PPT。** 按 [视觉规范](references/visual-design.md) 匹配用户模板，默认暖象牙白、陶土强调、衬线标题和克制配色。设计或解释科研图时，按 [图例与图文讲解](references/figures-legends-and-explanation.md) 选择图要显示的关系、定义视觉编码，并让文字指向具体图元；用实际样式解释必要图例，保留原图坐标与图例。优先使用可编辑文本、图形、表格及图表。标准构建支持数学机制、分支架构、任务解释、分阶段训练和复合实验证据；复杂内容按需要自定义并同样复核。定量证据来自原图或可追溯数据，生成插图只用于概念解释。

## 验收与交付

- 按 [构建与验收](references/build-and-verify.md) 检查来源和版本、模型和训练、实验协议及数字，再实际渲染最终 PPTX 的每一页。核对阅读顺序、公式层级、图例与图元是否一致、文字能否定位到图中关系，以及坐标、字号、越界和编辑性。渲染清单须与交付文件一致，修订后重新渲染受影响页面。自动报告提供线索，事实和讲解质量需要人工复核。
- 仅改指定页时启用严格保留检查，比较未授权页及其资源，必要时为插入或删除提供页映射。用同环境渲染前后稿并对照受保护页。科学事实错误、关键讲解遗漏、越权修改或关键内容不可读时先修复再标记完成。
- 默认交付一个已验收的可编辑 `.pptx`。保留原有备注，新增讲稿、备注或其他格式按用户请求提供。需要逐页口播时，用 `speaker_notes` 写入 PowerPoint 备注，回读核对页码与内容。内部规格、来源、渲染图和检查记录放 `work/`。有材料或工具缺口时说明尚未核实的内容和实际完成的检查。

维护技能时参考 [讲解回归](references/academic-presentation-regression.md)。跨篇符号与复杂遮挡机制按 [学术语言与机制](references/academic-language-and-mechanism.md) 审校。可用的科研绘图技能可辅助定制图解。
