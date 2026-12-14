---
name: academic-ppt-generate-edit
description: 从论文、报告、数据与真实模板生成学术 PPT，或对已有 PPTX 执行对象级局部编辑、压缩、换受众、图表替换和多轮修订；适用于要求保留母版版式、术语数值、图号单位、备注引用、逐页证据、原生可编辑文件、真实 PDF/PNG 预览、版本与回滚记录的任务。普通文档写作、单纯科研绘图或不需检查原稿的通用幻灯片美化和格式转换不应触发。
---

# 学术 PPT 生成与受控编辑

## 运行边界

本包安装后可能位于 `/skills/weekly-skill`。所有资源均相对于本 `SKILL.md` 所在目录解析，不依赖当前工作目录。输入根目录为 `/input`，工作目录为 `/app/work`，交付目录为 `/app/output`；在其他环境运行时通过命令行显式传入等价路径。

只读取任务和材料，不读取凭证。不得根据题名、领域标签或惯用文件名补造材料、实验结果、引用、模板或原稿。二进制 PPTX、PDF、PNG 和嵌入工作簿只在运行输出中生成，本包不携带预制答案。

## 输入发现与合同

1. 逐个读取 `/input/case.json`、`/input/task.md`、`/input/environment/resources.yaml`（若存在）及实际附件。递归盘点文件类型、大小与可读性，区分起始原稿、真实模板和证据材料；无法区分时报告并请求判定，不得把模板当作原稿。
2. 原样保留 `case_id` 和 `output_contract` 的全部字段。在计划的 `contract_mapping` 中把每个合同叶子字段（数组用 `output_contract.required_formats[0]` 形式）映射到相对交付路径和/或 `result.json` 点分字段；脚本核验文件和字段是否存在，未映射或缺失时不得标记 `completed`。额外结果字段可通过 `result_fields` 填入，但不得覆盖保留字段和实际状态。
3. 在 `/app/work/intake-checklist.json` 记录：任务路径、听众、时长、页数、生成或编辑路径、允许修改页和对象、禁止改动项、目标格式、渲染后端、缺失材料与冲突。任务未指定听众、时长或页数时，从 `case.json` 查找；仍缺失则标为无法判定，不得静默采用会影响成品的默认值。
4. 尽快写出首版 PPTX 和 `/app/output/result.json`，每形成一个可用版本立即更新清单和最后可用版本。输出目录专用于本次交付；`run` 会清理其自身生成的同名成品、`previews`、`evidence`、`versions` 和 `audit`，不得把无关用户文件放入这些路径。失败或部分完成也写 `result.json`，区分 `missing_input`、`conflict`、`failed`、`partial`、`completed`，并列出缺口；不能用“文件存在”替代内容或渲染验证。

## 路径 A：从材料生成

1. 必须读取实际模板 PPTX，列出母版、版式、占位符和主题尺寸。只选用模板中真实存在的版式，并在 `slide_specs[].layout` 中写出版式全名；多母版存在同名版式时，再用审计中的 `layout_partname` 唯一指定。不得用空白默认模板冒充真实模板。
2. 从论文、报告和数据中提取逐页主张、证据定位、数值、单位、图号与引用。页数严格等于任务要求；按听众决定背景、方法、结果和讨论的信息密度，按时长分配逐页时间。压缩是证据约束下的内容选择，不得为了凑页数复制或虚构主张。
3. 用 `slide_specs` 描述标题、正文、逐页主张、证据、备注、引用及可选原生图表。图表类别、系列和数值必须能定位到来源；保留原始精度和显示格式，单位与图号在页面、备注和证据记录中一致。当前数据模型仅支持常用柱形、条形、折线和面积图；其他类型明确报冲突，不得勉强替换。
4. 生成的文本框和图表必须保持原生可编辑，不得将整页渲染成图片。备注写入演讲提示、证据定位、时长和引用；同时输出逐页证据 JSON/Markdown。

## 路径 B：已有 PPTX 局部编辑

1. 编辑必须从真实原稿副本开始。先运行 `inspect`，盘点每页角色推断、原始页序号、演示文稿 slide ID、版式、对象 ID、文本、表格、图片哈希、图表缓存数据与嵌入工作簿、备注、外部关系和引用候选。角色是启发式标签，科学含义须结合材料判断。
2. 把编辑指令映射为 `revisions`。每轮包含唯一 `revision_id`（仅 ASCII 字母、数字、点、下划线、连字符）、非空理由、`allowed_slides` 和对象级 `edits`；未列入的页与对象全部受保护。对象 ID 使用审计输出的 `s001:sh007` 形式，禁止仅凭当前显示文本模糊定位。`source_evidence` 必须覆盖每页并分配 `duration_seconds`，总时长等于任务时长；`set_text` 和表格编辑必须带旧值断言，图表替换可带旧图表哈希断言。组内子对象可以审计，但当前编辑请求返回 `conflict`，不得退化为授权整个根组。
3. 压缩、换受众和术语统一通过显式 `set_text` 或 `replace_text` 完成；保持未授权文本、术语、数值字符串、图号和单位不变。图表替换只作用于指定 `chart` 对象，使用 `replace_chart` 保留原图表类型和样式，并明确类别、系列、数值、单位与数字格式；如实际文本边界与图表碰撞，可在同一对象授权内用 `x`、`y`、`width`、`height` 调整图表几何，禁止顺带移动其他对象。
4. 每个内容或图表操作必须同时选择：`preserve_associated: true`（原证据和引用仍适用）或提供更新后的 `claim`、`notes`、`citations`、`evidence`。这些字段是整页完整快照而非单对象增量，必须保留其他仍有效的对象来源；同页后一次操作不得无意遗漏前次证据。每次操作自动在备注追加修订理由并保留历史。可见引用优先通过 `citation_object_id` 更新；未指定时使用或创建名为 `CITATIONS_AUTO` 的可编辑页脚，并在证据文件中记录。不得把旧引用挂在已改变的主张上。
5. 每轮保存不可变版本，审计前后对象、备注、引用、页面非形状属性和图表数据。非授权页的结构或语义差异均为失败；真实渲染后，将允许对象的前后包围盒映射为像素区域，非授权页及授权页允许区域外的任何像素变化均失败，不设容差。渲染差异用于发现误改，不用于断言科学内容正确。
6. 多轮修订按顺序应用，版本号与 `revision_id` 一一对应。回滚使用 `rollback` 选择已有版本，或使用 `run --stop-after N` 从原稿确定性重建前 N 轮；不得以手工重打内容作为回滚。

## 计划文件与执行

计划结构见 `references/plan-schema.json`，完整合成示例见 `references/minimal-plan.json`。生成模式需要 `template_pptx` 和 `slide_specs`；编辑模式需要 `source_pptx` 和 `revisions`。所有路径由执行代理解析为实际绝对路径，脚本不会搜索或猜测附件。

在本 Skill 目录执行等价命令：

```bash
python scripts/pptx_pipeline.py inspect \
  --input /input/original.pptx \
  --output /app/work/original-audit.json

python scripts/pptx_pipeline.py run \
  --case /input/case.json \
  --task /input/task.md \
  --plan /app/work/plan.json \
  --work /app/work \
  --output /app/output \
  --render auto

python scripts/pptx_pipeline.py rollback \
  --output /app/output \
  --version v001
```

`--render auto` 优先调用 PATH 中的 LibreOffice `soffice`，适用于正式 Linux 运行；也可显式指定 `libreoffice` 或 `none`。正式包不包含 Windows 专用渲染脚本。仅在本地 Windows 回归中，可将包外 helper 的绝对路径写入 `ACADEMIC_PPT_POWERPOINT_HELPER` 后使用 `powerpoint`；helper 位于已安装 Skill 内会被拒绝。真实 PDF 由演示软件导出，PNG 由该 PDF 逐页栅格化；每个版本的 PDF 页数、PNG 数量和连续页名必须等于 PPTX 页数。无可用渲染器时仍保存原生 PPTX、逐页证据和结构检查，状态必须为 `partial`，不保留陈旧 PDF/PNG，并明确预览未验证。

## 输出与复核

最低交付集合：

- `academic_presentation.pptx`：原生可编辑成品；
- `academic_presentation.pdf` 与 `previews/slide-001.png` 等真实预览（有渲染后端时）；
- `evidence/slide-001.json` 和 `evidence/slide-001.md`：逐页主张、来源定位、备注、引用、图表数据及限制；
- `versions/versions.json` 与各轮 PPTX：版本、理由、差异、输入输出哈希和回滚方法；
- `validation.json`：页数、母版版式、对象差异、备注引用、图表、溢出/交叠、授权区域外像素差异及合同逐字段履约；
- `result.json`：保留合同字段，记录文件、来源、状态、不确定性、限制和变更。

重开最终 PPTX，核对页数、真实版式继承、对象可编辑性、文本和图表值、备注与引用联动。检查字体替换、文本溢出、交叠和裁切；组内文本实际边界仍需人工复核，自动检查结果须结合逐页 PNG 观察。对照原始证据核对科学主张，不得仅凭脚本通过推断内容无误。

回滚后重新运行验证。最终报告实际执行的后端、检查通过项、未完成项和人工确认事项；无真实对照时不得声称评分、质量提升或效率增益。

## 依赖与最小调用

Python 3.10+；依赖及安装命令见 `requirements.txt`。典型安装为 `python -m pip install -r requirements.txt`。正式真实渲染依赖外部 LibreOffice/soffice，不随包捆绑；PyMuPDF 和 Pillow 用于 PNG 与像素差异。PowerPoint 不是正式运行依赖，仅可作为使用包外 helper 的本地测试后端。

最小生成计划的命令为：

```bash
python scripts/pptx_pipeline.py run --case case.json --task task.md \
  --plan minimal-plan.json --work work --output output --render none
```

示例只说明接口，不是任何正式案例的预制答案。`--render none` 的结果必须标为未完成真实预览验证。

## 混合格式术语的局部修订

同段内因字体变化拆开的术语可直接用 replace_text，先核对全文非重叠匹配数。按逆序写回，替换串继承首字符格式，未命中文字保留原样。涉及上下标等需要多种格式的新串须单独复核，不自动推断。匹配段含换行或域、命中超链接、跨段、空搜索或次数不符均报告冲突。不要为绕过保护改写整页。导出后逐页复核换行和术语显示。
