# Native PPT Template Adapter v3

## 好任务

让科研汇报经得起三个追问。实际使用的是哪套母版和版式？数字和图表能否追到原文？换模板、换电脑导出后，听众还能否读到相同内容？适用于有目标 PPTX 的论文汇报和旧稿迁移。论文解读、证据范围和讲稿由调用 Agent 负责。

## 好作品

以页为单位绑定主张、证据和原生对象。先实例化目标版式，按母版号、版式号和实际占位符编号定位。用页边、页眉页脚和小型标识估算安全区。图表优先进入空槽，必要时拆分正文区。图片原字节等比嵌入，表格保留可编辑数值。标题、正文、图注和表格分别按 32–20、21–14、15–11、19–11 pt 估算，超出下限报警。字号估计不替代目检。

### 减少重复操作

有指定版式时写明 master 和 layout。灵活版式可省略 layout，工具会在指定母版（默认第一个）中按实际标题宽度、正文和图表区域、书写方向评分。显式 slots 或 media_slot 要配明确的 layout。纯迁移且源稿标题与备注完整时，计划可只含 template、starting、slide_count。若要求论文原始证据，仍需给每页补齐 sources 和 source_map。

在需要的页上从任务书独立填写 figure_count 和 table_count，检查计划遗漏。build 可追加 `--sheet /app/work/review.png` 生成编号总览，路径应在输入、交付目录之外。总览来自本次导出的逐页 PNG，不增加 Office 渲染次数。放大原页核对小字和坐标轴，按告警页修复，避免无依据的全稿重排。

### 环境与最小复现

使用 Python 3.10+。在独立环境执行 `python -m pip install python-pptx==1.0.2 Pillow pypdf`，lxml 由 python-pptx 引入。安装 LibreOffice 与 Poppler，确保 soffice 或 libreoffice、pdftoppm 可执行，临时目录可写。PDF 文本优先用 pdftotext，pypdf 为可选后备。用 fc-list 或系统字体清单确认模板中英文字体可用。缺字时先补字体或记录批准的替代。测试过 Python 3.12、Pillow 13、LibreOffice 26.2.4。

在此目录放好自备的 input/target.pptx。以下为合成接口示例，在空的演示工作目录使用，勿套用到正式材料。生成的示例只检查一页流程。更完整的参数见 SKILL.md。

```sh
python - <<'PY'
from pathlib import Path
import json, subprocess, sys
def run(*args):
    return subprocess.check_output([sys.executable, "adapt.py", *args], text=True, encoding="utf-8")
inv=json.loads(run("inspect","input/target.pptx"))
layout=next(x for x in inv["masters"][0]["layouts"] if any(s[0] in ["TITLE","CENTER_TITLE"] for s in x["slots"].values()))
case={"case_id":"demo","output_contract":{"deck":"path","preview":"path","evidence_map":"array"}}
plan={"template":"target.pptx","slide_count":1,"source_map":{"S":"Synthetic example, this paragraph"},"slides":[{"layout":layout["layout"],"title":"Template check","sources":["S"],"notes":"Synthetic example only."}]}
for name,obj in [("demo-case",case),("demo-plan",plan)]:
    Path(name+".json").write_text(json.dumps(obj),encoding="utf-8")
print(run("build","demo-case.json","demo-plan.json","input","demo-output"))
PY
```

示例返回 `{"status":"complete","alerts":[],"slides":1}` 的前提是实际构建和检查均通过。检查 demo-output 的 result.json、audit.json、presentation.pptx、presentation.pdf 和 slide-1.png。正式运行用 SKILL.md 的目录和原始文件。归档计划及输入版本，按 audit.json 中的页码、对象、来源、原图哈希、实际导出哈希和异常复核。重跑同一专用目录会更新生成文件，单文件原子替换，最后写 result.json。只采信本次清单中的产物。缺图、缺备注、证据未绑定或无渲染时保留 partial。用 --no-render 做结构排错。

### 边界与维护

输入使用可打开的 PPTX、普通文本、矩形表及 Pillow 可读的 PNG/JPEG。以目标文件为准，模板样例页会被移除，保留母版、版式和主题。旧稿迁移保留文字和普通备注，复杂格式可能简化。原生图表、组合、链接、动态域、裁切和旋转需要复查或另行处理。原样保留输入文件。有意竖排的页设 vertical 为 true。嵌套类型、枚举和必填检查只覆盖 JSON Schema 子集，复杂约束须独立验证。字体列表、PDF 文本包含关系和几何检查无法证明事实正确、图例清晰或主题对比度足够。更新 python-pptx 后复查 OOXML、母版关系和三线表。

## 好效果

本地合成对照中，初版 v3 直接生成双图页和可编辑三线表，迁移了含双图、表格及备注的 4:3 旧稿。旧版需要额外修复。允许各臂自行补写代码后，裸跑、旧版和 v3 的三项交付均通过内容复核，未观察到 v3 的总耗时优势。后续修正继承竖排和全大写检查，改进主题色及图注距离。优化后对三组相同材料重新自动选版，九页均通过结构与渲染检查。另做单图缺失、整表缺失两次反例，均能在指定数量后定位缺项。以上为开发验证，不代表官方 DeepSeek Harness 结果。
