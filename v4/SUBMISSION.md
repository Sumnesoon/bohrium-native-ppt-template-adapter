# Native PPT Template Adapter v4

## 好任务

论文汇报常在换模板时丢失图表数据、压缩标签或混淆证据和结论。目标是让一份真实材料在目标 PPTX 内仍然可以编辑、讲解、定位和复验。适合从论文组织新汇报，或在保持页序、事实和普通讲者备注的条件下迁移旧稿。科研论断、证据范围和原文定位由调用 Agent 核实。

## 好作品

### 环境

使用 Python 3.10+。在独立环境运行 `python -m pip install python-pptx==1.0.2 Pillow pdfplumber`，lxml 由 python-pptx 引入。机器需安装 LibreOffice、Poppler 和模板指定字体，保证 soffice 或 libreoffice、pdftoppm 在 PATH 中，临时目录可写。PDF 位置核验优先使用 pdfplumber，也可用 pdftotext -bbox 回退至词框。两者均缺时会报告 WARN，须人工逐页核对。开发环境使用 Python 3.12、Pillow 13、pdfplumber 0.11.9、LibreOffice 26.2.4 和 Poppler 26.11。升级 python-pptx 后重新核验 XML、占位符和内嵌数据关系。

### 最小调用示例

在新工作目录放置自己的 input/target.pptx，将脚本所在目录作为第一个参数传给以下示例，例如保存为 smoke.py 后执行 `python smoke.py "/path/to/skill"`。示例不需要预制答案。正式任务改用原始 case 和实际来源。

```python
from pathlib import Path
import json, subprocess, sys
S = Path(sys.argv[1]).resolve()
def call(script, *args):
    p = subprocess.run([sys.executable, str(S / script), *args], capture_output=True, text=True)
    print(p.stdout)
    if p.returncode:
        raise SystemExit(p.returncode)
case = {"case_id":"sample","slide_count":1,"output_contract":{"deck":"path","preview":"path","evidence_map":"array"}}
plan = {"template":"target.pptx","source_map":{"D":"Synthetic example, this document"},
        "slides":[{"title":"Template inspection","body":["Editable text"],"sources":["D"],"notes":"Demonstration only."}]}
for name, value in [("case.json", case), ("plan.json", plan)]:
    Path(name).write_text(json.dumps(value), encoding="utf-8")
call("adapt.py","inspect","input/target.pptx")
call("adapt.py","build","case.json","plan.json","input","output","--sheet","review.png")
call("audit.py","input/target.pptx","output/presentation.pptx","--pdf","output/presentation.pdf",
     "--ledger","output/audit.json","--out","recheck.json")
```

一次通过的 build 示例为 `{"status":"complete","alerts":[],"slides":1,"inspection":"PASS","rounds":1}`。示例仅说明接口。

### 参数和工作流

- inspect 的 template 和 --starting 接受实际路径。输出以点为单位，含画布、比例、母版主题字体和主色、版式、保留区域、页脚类占位符与实际可写槽位。旧稿另列非空对象及表格值。
- build 的四个位置参数依次为 case JSON、计划 JSON、输入根和独立输出目录。两目录不能互相包含。--sheet 指向两目录之外的工作区 PNG。--no-render 只做结构调试并保留 partial。正式产物需要真实导出。
- 计划的 template、starting、materials 数组和图片 file 均相对输入根。materials 可列出原始论文和数据，写入摘要。source_map 将短键映射到文件、页码、图号或章节。每行 slides 提供 title、body、sources、notes，必要时补 claim、seconds 和计数。body 支持字符串或段落数组，段落可写成 {"text":"**H**_{2}O","level":1}，支持基础上下标和加粗。公式使用核实过的 Unicode、上下标或带定位的原始图。原始美元符号公式触发复核。
- audience、duration（秒）、starting 和 required_figures 优先读取 case，缺省时使用计划。required_figures 可填最少图片数，或按 file、id、figure_id、source、label 之一标识的数组，如 [{"file":"panel.png","page":2}]，page 从 1 开始。按已插入的图验收，表格和图表不抵数。页级可另设 required_figures 或精确的 figure_count。用 changes、uncertainty 记录变更和边界。用 files 指定 pptx 和 pdf 的本地文件名，bindings 映射返回字段到 pptx、pdf、pngs、pages、exceptions 等状态字段。通过 result_fields 提供其他层级值。检查支持必填、类型、范围、枚举和数组子集，封闭契约只豁免顶层必交 case_id、status，未声明的 adapt_audit 另存 audit.json，嵌套字段仍严格检查。复杂 JSON Schema 仍需独立验证。
- 默认从实际实例化的版式按可用空间、标题高度、书写方向和媒体需求筛选。可指定 master、layout，均从零开始；显式 slots 用真实 idx 字符串，media_slot 用整数。按需设置 footer 为页脚文本、page_numbers 为 true，依赖实际页脚和页码槽。保留竖排时设 vertical 为 true。单个媒体优先绑定匹配类型或通用 OBJECT 空槽，多图按网格排放。保护有填充、线条或内容的模板装饰，整版背景保留在母版或版式，不视为障碍。
- 固定页数时在 case 或计划中给出 slide_count。旧稿按原页迁移。生成模式只有在允许自由页数且无 slide_count、starting、duration 时才可设置 paginate 为 true。可分割普通长文或独立矩形表，续表重复首列和表头。带固定时间、显式 slots 或图文混排的页不自动拆分。逻辑页与物理页对应关系保存在 pages。固定页无法在字号下限内放下时保留 partial，不能丢弃证据或私自增加页数。
- 输出目录包含 result.json、audit.json、inspection.json、可编辑 PPTX、对应 PDF 和逐页 PNG。audit.json 保留页级证据、对象、主题、备注、SHA-256 和修复记录。inspection.json 给出 status、metrics、issues、history 和 unresolved。PASS 表示已执行的工程检查通过，WARN 提示复核，FAIL 定位未解决问题。build 退出码 0 表示完成，1 表示 partial，2 表示调用或读入错误。audit.py 可只传模板和 PPTX 做结构检查，再按需提供 --pdf、--ledger 与 --out。没有 PDF 几何证据时不能获得完整 PASS。旧账本缺 data_sha256 时跳过工作簿摘要比对，仍查图表与已有文件摘要。PDF 文本比对折叠兼容字符及常见项目符号，不能证明上下标排版无误。更新文件时原子替换，最终以本轮结果清单为准。

## 好效果

同一份五页合成研究汇报，分别迁移到三种目标模板。两名独立的同模型 Codex Agent 使用相同输入和要求，每组批量处理三例，共限 360 秒、10 次工具调用，轮询除外。基础组自行编程，另一组使用本 Skill。均用无界面 LibreOffice 导出 PDF，pdftoppm 生成 110 dpi PNG。每格按「基础组 / Skill」排列。

| 迁移 | 统一复检 | 原生槽位数 | 构建耗时（秒，含导出） |
|---|---|---:|---:|
| A 4:3 → 16:9 | WARN / PASS | 12 / 9 | 8.375 / 9.614 |
| B 16:9 → 4:3 | WARN / PASS | 12 / 9 | 8.329 / 9.075 |
| C 4:3 → 16:10，无可写槽位 | WARN / PASS | 0 / 0 | 8.718 + 8.968 / 9.031 |

- 两组均为 3/3 complete。六份结果各有 5 页、2 张原图、1 张可编辑表格、1 个原生图表，原图字节、表格值、图表数据、嵌入工作簿和备注与源稿一致。每份的 13 个母版、版式和主题部件均匹配，未检出重叠或越界。
- 对两组使用同一个 audit.py，仅传目标模板、成稿和 --pdf。基础组每份有 9 个对象未显式指定完整字体映射，属于 WARN，不能据此认定出现乱码。Skill 三例均 PASS，另加 --ledger 核验也均通过。基础组在 A、B 使用更多原生槽位，C 两组均回退到可编辑对象。
- 整批从首条命令到末次检查用时 145.63 / 79.06 秒，工具调用 8 / 6 次，基础组另有一次轮询。基础组 C 为统一配色重建一次，Skill 未重建。Skill 的首次构建均稍慢，整批耗时较少。工具调用按整批计，未拆成逐例模型请求。每组只跑一轮，同一内容的三种模板变体不能代表官方隐藏案例或稳定加速比。

### 工程边界

保留目标模板的母版、版式和主题，重新打开核对部件和关系。支持原图等比嵌入、可编辑三线表和带内部工作簿的普通原生图表。检查每个对象在 PDF 中的文字和位置，结合真实 PNG 检查空白页。标题、正文、图注、表格的字号下限分别为 20、14、11、11 pt，行内上下标按比例缩放。可修复的越界、内容框重叠、文字缺失或字号问题触发一次针对性重排，复检仍失败则报告页码和原因。缺数据、非法输入或模板矛盾直接报告，避免盲目重试。

复验时可分别断开图源、改变图表数量、加入密集列表，再核对 history 与最终文件。组合图形、外链、旋转裁切、合并表格、嵌套图表依赖、动画与高级公式不保证无损迁移。模板颜色和字体映射不等于渲染环境具备所有字体。导出的字体清单、字符框和形状几何无法证明科研正确性或所有像素可读。需逐页目检图例、下标、脚注、遮挡和反差。此版本未使用官方隐藏案例进行评分。
