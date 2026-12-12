# 构建脚本规格：`scripts/build_deck.py`

组会精讲先按 [journal-club-density-and-figures.md](journal-club-density-and-figures.md) 决定整套页数预算、每篇主次和原文总图的放置；布局按讲解需要组合。论文原始模型图优先用大图版式展示，再展开机制。出处、改绘和示意性质保留在简短图注，不用制作过程说明充当标题。

规格是一个 UTF-8 JSON 文件，放在 `OUT/work/deck.json`。支持通用版式和科研结构化版式。内容超出布局能力时使用定制可编辑页。 字段字数是排版建议；压缩导致难懂时应拆页。页面文案先按 [chinese-paper-explanation.md](chinese-paper-explanation.md) 完成人工复写。相对路径（首页、图片、输出）都相对规格文件所在目录解析。

```text
python "SKILL_DIR/scripts/build_deck.py" "OUT/work/deck.json"            # 输出到规格里的 output
python "SKILL_DIR/scripts/build_deck.py" "OUT/work/deck.json" -o "OUT/主题-完成版.pptx"
```

构建命令可加 `--strict-layout`。存在首页、折行、内容溢出或版面不足警告时返回非零并停止保存。先压缩重复内容、调整布局或拆页，再实际渲染复查。

完整可运行的例子：[examples/flow-matching/spec.json](../examples/flow-matching/spec.json)。

## 顶层字段

| 字段 | 说明 |
|---|---|
| `lang` | `zh`（默认）或 `en`；决定页眉、栏目标签和换行规则；中文默认使用研究背景/方法框架/方法创新/实验结果等学术栏目 |
| `output` | 输出 `.pptx` 路径 |
| `compact_text` | 可选布尔值，默认 `false`。用户允许稍小字号时可设为 `true`，构建脚本的标题与正文起始字号下调 1.5 pt，正文仍最低 13 pt。用户允许时，定制版式的非关键说明可单独使用 12–13 pt，并须实际投影渲染检查；不要因减少页数损害原图可读性。 |
| `cite` | 页脚出处，如 `Lipman et al., ICLR 2023 · arXiv:2210.02747`；`cover` 里的 `cite` 会覆盖本组后续页 |
| `slides` | 按顺序排列的页面；每个 `cover` 开启一组新论文，进度条按组重置。组内超过五个内容页或重复使用布局时，进度条显示本组页序 |

每页都可用 `eyebrow` 覆盖默认栏目页眉，用 `source` 覆盖本页页脚出处。

只有用户需要讲者备注时才提供 `slides[].speaker_notes`。值为非空的纯文本，可换行。构建器写入对应页的原生备注，未提供时不创建备注。关键数据、条件和结论仍应出现在投影上。局部改稿先遵循原页备注的保留范围。

## 文字标记

- `**强调**`：加粗；在核心想法、待解决问题、方法导语、本文改变等位置显示为陶土色。
- `x_{t}` 下标、`x^{2}` 上标、`~{Ho 2020}` 小号灰色引用。
- `\n`：手动换行。标题含 `\n` 时，脚本会缩小字号直到每行不再折行，用来避免把词拆开（如“训/练”）。
- 公式直接写 Unicode（`ℒ θ σ ∇ 𝔼 ‖ ²`），配合 `_{}`、`^{}`；不要写 LaTeX 源码。

## 版式与字段

字数指中文字符的大致上限，按 13.33 × 7.5 in 画布和默认字号估计；英文约按 2 个字母折 1 个字。超出时脚本会缩字号或报警。

### `cover` 标题页

| 字段 | 上限 | 说明 |
|---|---|---|
| `eyebrow` | 20 | 会议/期刊与年份 · 领域，如 `ICLR 2023 · 生成建模` |
| `title` | 2 行，每行 ≤ 13 | 中文题名，概括核心改变，不是原题直译；用 `\n` 控制断行 |
| `original_title` | 1–2 行 | 原文题目 |
| `authors` / `affiliation` | 各 1 行 | 作者过多时写前 3–5 位加 `et al.` |
| `idea` | 80 | 核心想法：改变了什么，带来什么 |
| `first_page` | — | 论文 PDF（自动渲染第 1 页）或首页 PNG/JPG，**必填** |
| `first_page_caption` | 20 | 如 `原文首页 · arXiv:2210.02747v2`、`原文首页 · Nature Methods 2024` |

### `background` 背景与问题

| 字段 | 上限 | 说明 |
|---|---|---|
| `title` | 28 | 结论式标题，一行 |
| `context.text` | 100 | 研究场景：任务输入/输出、当前实验或应用情境 |
| `context.example` | 40 | 具体例子，自造的写“示意”；可选 |
| `prior[]` | 2–3 条 | 每条 `name` ≤ 10，`cite` 写作者+年份，`did` ≤ 30（进展），`limit` ≤ 35（不足及其适用条件） |
| `gap.text` | 40 | 研究需求：一句具体的能力缺口 |
| `gap.approach` | 50 | 本文思路：说明采用什么方法回应需求，与方法页衔接，避免重复设问 |
| `gap.question` | 40 | 兼容旧规格的研究问题；新规格优先使用 `approach`，两者同时出现时只展示 `approach` |

### `method` 方法与实现

| 字段 | 上限 | 说明 |
|---|---|---|
| `title` | 28 | 结论式标题 |
| `lede` | 80 | 一句话核心思路，回应背景页的问题 |
| `lanes[]` | 1–2 条 | 每条 `label`（如 训练/推断）+ `steps`；只有一条流程时可直接写顶层 `steps` |
| `steps[]` | 3–5 步 | `name` ≤ 8；`text` 每行 4 步时 ≤ 30、3 步时 ≤ 40；最关键的一步加 `"key": true` |
| `formula` | — | `text` 一行公式；`note` ≤ 60，解释符号或定理的作用；可选 |
| `figure` | — | `{"path": ..., "caption": ...}`：改为“左原图、右步骤”版式，用于原文方法图本身就清楚的情况 |

### `innovation` 关键创新

| 字段 | 上限 | 说明 |
|---|---|---|
| `title` | 28 | 结论式标题 |
| `items[]` | 2–3 条 | `name` ≤ 9；`before` ≤ 40（已有方法，回指背景页前作）；`after` ≤ 40（本文改进）；`why` ≤ 30（主要作用，必要时带一个关键数字，区分设计意图和实验证实） |
| `summary` | 50 | 一句话核心转变；可选 |

### `evidence` 证据（可合并，实证结论仍需展示对应证据）

左侧放一种主证据，右侧放结论：

| 字段 | 上限 | 说明 |
|---|---|---|
| `title` | 28 | 结论式标题，写清比较条件 |
| `table` | ≤ 6 行 × 5 列 | `columns`、`rows`（字符串）、`highlight_row`（本文所在行，从 0 计）、可选 `widths` 列宽比例；表头写指标方向 `↓/↑` |
| `chart` | ≤ 7 类 | `categories`、`values`、`highlight`（本文类别名）、`number_format`；单一指标的横向条形图。可用 `metric_label`（优先）或 `series` 给出可见指标标题，包含单位及方向 |
| `figure` | — | 原图或关键面板的图片路径 |
| `caption` | 80 | 数据来源（原文表/图号）、数据集、设定和指标含义 |
| `points[]` | 2–3 条，各 ≤ 50 | 每条以 `**结论词**：` 开头，对应一条创新 |
| `boundary` | 70 | 结论成立的边界或未验证的解释 |

条形类别直接标名时不重复添加系列图例。类别与数值须非空、等长，类别名称非空且唯一；`highlight` 必须指向已有类别，数值必须有限且不能是布尔值。内置非负条形图从零起算，禁止以自动截断基线夸大条长差异；其他尺度需用另行验证、清楚显示坐标的图型。`series` 不再只留在隐藏的图表数据里：旧 `evidence` 图会把 `metric_label` 或 `series` 显示在图上方。若两者均省略，必须在可读的图注或相邻说明中交代指标、单位及方向；构建器不能凭标题猜出含义。右栏说明直接引用图中的类别、行列或面板，不让自动段落编号假装是图中标注。

## 科研语义规格与可编辑版式

参考 [五页合成示例](../examples/scientific-workflow/spec.json)。`deck.json` 可作为唯一规格。保留旧版布局和命令。新增布局使用 `research` 记录来源和证据，使用 `slides[].science` 记录听众问题及页面证据；图形节点、训练卡片、协议和结果视图复用相同的记录。简单页可只用原有字段。

### 来源、任务和实验

| 记录 | 必需字段与引用 |
| --- | --- |
| `research.evidence[]` | `id`、`source`，写出论文版本及图、表、公式，或项目提交、报告、运行记录的定位 |
| `research.modules[]` | `id`、`label`，用于架构和训练的共同标识 |
| `research.tasks[]` | `id`、`target`、`input`、`output`、`checkpoint_id`、`claim_scope`、`module_ids`、`training_evidence_ids`；可选 `label`、`readout`、`head_training`、`prediction_unit`、`comparison_unit` |
| `research.checkpoints[]` | 可选注册表：`id`、`label`、`module_ids`、`evidence_ids`，可用 `stage_id` 指向实际产出阶段；提供注册表后，所有任务和实验的检查点必须可以解析 |
| `research.experiments[]` | `id`、`question`、`dataset`、`split`、`training_inputs`、`test_inputs`、`target`、`checkpoint_id`、`claim_scope`、`evidence_ids`、`metric`、`comparisons`、`results`；可用 `task_id` 指向同一检查点上的任务 |
| `slides[]` | 新版式页填 `id`、`layout`、`title`、`science.question`、`science.takeaway`、`science.evidence_ids`；按需要记录 `science.task_ids`、`science.prerequisites`（前置知识短语）、`science.depends_on`（更早页面的 ID）、`science.next_slide`（后续页 ID）与本页 `boundary`。页脚默认从证据来源合并，`source` 可覆盖为精简出处 |

架构、训练与实验使用稳定 ID 回指相同对象。独立原型用独立的任务或实验记录并标明其检查点。每个实验写清划分单位与留出方式，以及推理时可见的输入。解释同配置对照和消融各改变了什么，指出项目数据与论文证据的出处。

任务的 `readout` 解释如何从模型状态得到预测量；`prediction_unit` 是一次预测针对的对象，`comparison_unit` 是比较或聚合结果的单位。两者不能由“单细胞/群体”标题代替。实验可填 `sample_unit`、`split_unit`、`evaluation_unit`，指标可填 `metric.meaning`；这些信息会显示到实验页。任务 ID 与检查点一致不等于输入/标签语义一致：仍需人工对照 `task.input/output` 与实验 `test_inputs/target`。使用不同输入或目标的派生任务，应建立独立任务记录并说明变化，不能只复用旧 ID。

`metric` 含 `name`（必要时含单位）和 `direction`（`minimize`、`maximize`、`target_match`）。`comparisons[]` 使用 `id`、`label`、`role`（如 `proposed`、`matched_baseline`、`ablation`），每个对照填 `controlled_change`。每行 `results[]` 写 `id`（数据集/队列显示名）、`values`（方法 ID 到原始数值的映射），`target_match` 每行另填实测 `target`。使用数值或十进制字符串保存源精度。等权均值默认开启，指定 `aggregation: "weighted"` 时每行注明正权重 `weight`。可选 `protocol` 保存按顺序显示的步骤短语。

用 `derived[]` 声明 `kind`、`method` 及显示 `label`。支持 `mean`、`best_rows`（原始精度并列均计入）、`difference`（按指标方向计算的改进差值，沿用源单位）、`relative_improvement`（以正数基线为分母，两组均值的相对改进）。后两种填写 `baseline`，`target_match` 以对实测值的平均绝对误差计算改进。可填 `expected` 和 `tolerance` 与已核实的参考数值比对，相对改进用比例表示。百分点差用百分点标签和对应的源单位。结论数字引用这些结果，并人工核对写入标题和自由文案的数字。

### 新增布局

| 布局 | 可编辑内容与使用场景 |
| --- | --- |
| `mechanism` / `architecture` | 网格节点、分支箭头、语义图例。节点填 `id`、`label`、`row`（0–2）、`col`（0–4），可填 `detail`、`kind`（`input`、`operation`、`output`）和 `module_id`。边填 `from`、`to` 和 `kind`（`flow`、`supervision`、`feedback`）。数据流从左到右。安排分支时为长连线留出空格，必要时逐线改用自定义图。 |
| `mechanism` / `architecture` 的 `formula` | `text` 采用 Unicode 和上下标标记，`note` 说明数学作用，`symbols[]` 用 `id` 和 `meaning` 声明变量。脚本检查已声明符号是否出现，逐项回查公式及全部重要符号。分式、积分和矩阵可用经实际渲染验证的原生 PowerPoint 数学对象，或使用可读的矢量公式并标明编辑限制。 |
| `walkthrough` | 用同一组输入并排推演两种做法。自动标为示意，沿用 `science` 来源和前置页检查。见[算例推演](#算例推演)。 |
| `tasks` | 用 `science.task_ids` 选择 1–2 个任务，并为所选任务填写 `readout`。从任务记录生成“输入—转换方式—输出”、单位、模块及读出训练卡片。用 `science.takeaway` 解释两项任务如何联系。 |
| `training` | 1–5 个 `stages[]`，每阶段填 `id`、`label`、`data`、`module_ids`、`evidence_ids`。用 `inherits` 引用前置阶段。旧规格继续使用 `supervision`、`updates`、`frozen`；新稿推荐下述 `learning`，它替代这三个显示字段，不必重复维护。 |
| `experiment` | `panels[]` 包含 1–2 个 `experiment_id` 和 `view`（`table`、`bars`、`differences`），可选 `heading`、`precision`、`show_derived`。同一实验的双面板共享页顶协议，`protocol` 生成为可编辑步骤框；两项实验保留各自协议。表格原生可编辑，按源值标出每行最优预测，实测目标单列。内置条形图仅支持非负值，从零基线度量长度，显示均值并保留嵌入数据。负值指标使用表格或另行验证的有符号图。 |

每个输出和数据分支都须有完整的输入到输出路径；仅参与训练的监督标签可不进入推理数据流。内置图解检查连线穿过第三节点及反向箭头重合，严格模式会阻止保存。它不是自动避障器，复杂残差、环路和交叉连线需调整网格或定制路由。

### 先猜再揭示与逐组差值

[五页机房费用示例](../examples/capacity-replay/spec.json)示范两条请求、派单规则、逐组差异和更换参照。全为合成数据。按需选用下面的功能。

**先猜再揭示。** 在完整的 `walkthrough` 前紧挨着放一页同布局提问页，指定 `show_steps` 为已知的前几行数，至少留一行未揭示。提问页拥有自己的 `id`、`science` 和按需设置的 `speaker_notes`。把 `science.next_slide` 指到答案页，`science.takeaway` 写成观众可用当前数据作答的问题。两页共用相同的中性 `title`、`boundary` 和证据 ID。只在答案页写 `given`、两列标题和 `steps`。两页共享行高与位置，未揭示的单元在提问页不生成。检查标题、页脚和已露出的原因列是否泄题。讲者备注和下一页在文件中仍然可读，做独立理解测试时只提供相应页的投影。

**逐组差值。** `experiment` 页面可使用一个全宽面板，例如 `{"experiment_id":"cost","view":"differences","baseline":"mean","row_header":"机房","precision":0}`。同一实验有一个指定参照和一至两个对照，按原始行顺序显示原值及差值。越小越优时用参照减去对照，越大越优时相反，正数向右。各列共用绝对值最大的差作为量程。计算保留原值的必要小数位，超过八位时先换合适的度量单位。按实测目标接近程度评价的指标用 `table`。条形与文字均可编辑，改数时从同一份规格重建。组合并不自动证明统计配对或显著性，逐行核对可比样本、单位及评价条件。

让读者在投影中先找到一行，核对两个原值和正负号。换一个更强的参照或换一组输入，观察解释是否仍成立。暂时无法解释组间反转时，给出反例和结论范围，不补造原因。

## 算例推演

使用 `walkthrough` 的[完整四页示例](../examples/masked-pooling/spec.json)包含机制图、一次受控改变、各项贡献和常数输入检查。算例只用于教学。报告真实效果用可核验的实验图或数据表。

- 用 `title` 提问或给本页结论，用 `given` 描述共用的输入、条件和唯一改变项。该字段占用引导语的位置。`left_label` 和 `right_label` 分别标明两种做法。
- `steps` 有 2–4 行。每行提供非空文本 `name`、`left`、`right`、`why`，将同一中间量的两种取值放在同一行，说明为什么变化或为什么不变。列间保持同一单位、精度与符号。脚本突出首个文字不同行，忽略加粗标记及多余空白。它不会验证代数等价、正确率、因果关系或重算任意表达式，须独立核算。
- `science.takeaway` 显示在底部，解释这一步怎样改变最终判断。`boundary` 可列适用条件或进一步检验。内容太多时拆分问题，保持每一步都可读。

### 图例与图文对应

机制/架构图根据实际出现的类型生成图例。图和图例共用样式：`flow` 为石板蓝实线箭头，`supervision` 为深陶土虚线箭头，`feedback` 为橄榄点划线箭头；节点的 `input`、`operation`、`output` 分别为白、浅灰和浅陶土填充。这些表示当前图的对象/关系类型，不自动表示前作、创新、有效性或证据等级。关键关系还有线型和文字，避免只靠颜色解码。

页面可选 `legend_labels`，只覆盖实际使用类型的显示文字。例如图中确有数据流与终点监督时：

```json
"legend_labels": {
  "flow": "数据或状态传递",
  "supervision": "训练终点提供监督"
}
```

可用键为 `flow/supervision/feedback/input/operation/output`，但图中未出现的类型不得写入；其余使用默认短定义。值须为非空文字。修改标签不会改变箭头路由、样式或科学语义，不能将监督关系改名冒充梯度更新。内置线样为 0.48 in，图例以正文大小测量、换行，并在图下预留空间；装不下时严格构建失败，应精简说明或拆页。

正文仍需指出图上的具体节点、分支、曲线或数据位置。图例说明编码，短解释说明运算和比较；原图与数据图的取舍、图注、直接标签和口播分工见 [图例与图文讲解](figures-legends-and-explanation.md)。原生样式检查不解析任意截图中的图例，不自动证明标签科学正确。

`precision` 是表格的起始显示精度。若舍入造成并列、打破源值并列或反转排名，构建器会提高至源精度（最多 8 位）。`target_match` 同时计算显示预测与显示实测目标的距离，避免表中高亮与观众看见的距离矛盾；源精度也包含实测目标。8 位仍无法保持排序时显示说明。排名始终使用原始十进制值。高亮只表示该指标下的数值排名，不表示显著性。

### 训练过程 `stages[].learning`

```json
{
  "input": "起点状态、动作与时间间隔",
  "prediction": "两次共享转移和解码给出的预测向量",
  "target": "中间和终点的实测向量",
  "loss": "解码两次预测状态，累计与实测量的均方误差",
  "sample_unit": "一条三时点轨迹",
  "split_unit": "独立轨迹 ID",
  "trainable_module_ids": ["transition", "action_encoder"],
  "frozen_module_ids": ["encoder", "decoder"],
  "action": {
    "mode": "conditioned",
    "representation": "动作类别和强度编码为向量",
    "injection": "与当前状态拼接后输入转移函数"
  },
  "rollout": {
    "mode": "free_running",
    "state_source": "下一步读取上一步预测，不读取真实中间状态",
    "steps": 2
  }
}
```

`prediction` 和 `rollout` 可省略。推荐填写 `prediction` 区分模型产生的预测与 `target` 中真实可获得的监督；例如自监督重建的目标是实测输入 x，模型预测才是 x̂。静态阶段不需要 `rollout`。`action.mode` 为 `none` 时不再填写表示或注入位置。展开模式为 `single_step`、`teacher_forced`、`free_running` 或 `mixed`，`state_source` 明确实际来源；`steps` 可省略，填写时应为正整数。训练与固定模块必须互斥并完整覆盖本阶段 `module_ids`。参数冻结不等于中断经过该模块的梯度，损失说明应与实现对应。

丰富训练卡片每行最多两张；过密时拆成多页，不能省掉动作入口或损失约束来通过排版。参见 [六页完整教学示例](../examples/teaching-workflow/spec.json) 与 [讲解契约](explanation-contracts.md)。示例所有数字均为合成，不是研究证据。

### 构建前检查

```text
python scripts/scientific_spec.py work/deck.json
python scripts/check_storyboard.py work/deck.json
python scripts/build_deck.py work/deck.json --strict-layout
```

Linux 环境支持已安装的 Noto CJK 和 DejaVu Math 字体；找不到字体时会使用近似宽度并给出警告，严格排版拒绝基于近似宽度宣称通过。任何平台仍须实际渲染；字体测量不能覆盖 PowerPoint 与不同导出后端的全部差异。

在同一份规格中提供故事板分组时，使用 `papers[].slide_ids`、`project_slide_ids` 和授权后使用的 `cross_paper_slide_ids` 指向顶层页面 ID。纯项目模式默认使用顶层页面，项目页填 `source` 便于范围检查。论文页填 `purpose`，原文总图填 `visual` 和 `source`，单项实验取舍可记录 `experiment_id`。兼容原有嵌套故事板。详见 [组会规范](journal-club-density-and-figures.md)。

## 自定义布局

在 Python 里复用同一套页面框架、配色和字体。

```python
import sys
from pathlib import Path
sys.path.insert(0, r'SKILL_DIR/scripts')
from build_deck import Deck, W, MX, BOTTOM

spec = {'lang': 'zh', 'cite': '作者, 会议 年份'}
deck = Deck(spec, Path(r'OUT/work'))
deck.group = ['background', 'method', 'innovation']            # 进度条显示的栏目
s = deck.new_slide()
top = deck.chrome(s, {'title': '机制放大：……', 'eyebrow': '它是怎么做的'}, 'method')
deck.text(s, MX, top, 6.0, '正文，支持 **强调** 与 x_{t}', 15)  # 返回实际高度（英寸）
deck.rect(s, 7.2, top, W - MX - 7.2, BOTTOM - top, 'panel', radius=0.06)
deck.prs.save(r'OUT/主题-完成版.pptx')
```

可用组件：`text`（返回高度，`draw=False` 只测量）、`fit`（求能放下的最大字号）、`rect`、`line`（`head=True` 带箭头）、`badge`（编号圆点）、`picture`（按比例放入框内）以及各版式方法 `cover/background/method/innovation/evidence`。颜色名见 `C`，含义见 [visual-design.md](visual-design.md)。
