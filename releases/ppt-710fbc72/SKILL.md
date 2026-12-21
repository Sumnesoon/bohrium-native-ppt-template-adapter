---
name: native-ppt-template-adapter
description: Build or migrate editable academic PPTX in a supplied template, with per-slide evidence, native tables, original figures and real PDF/PNG previews. Use for research talks and deck reformatting.
---

## 1 Inspect
Read /input/case.json, task.md, workorder and actual materials. Record strict audience, language, time, page count, required figure numbers, filenames and output_contract. Read the full paper including legends and limitations. Work in /app/work. Set A=/skills/weekly-skill/adapt.py. Run `python "$A" inspect TEMPLATE [--starting OLD.pptx]`. Use returned master/layout indices and instantiated idx (boxes in points). For flexible templates omit layout to select by actual geometry. Pin mandatory layouts and all explicit slots. Never guess slots, start blank, or flatten pages.

## 2 Plan
Write plan.json. Example only, substitute real paths relative to INPUT_ROOT, indices, claims, units and locators.
```json
{"template":"target.pptx","slide_count":1,"source_map":{"F":"paper.pdf p.6 Fig.3b"},"slides":[{"master":0,"layout":1,"title":"One bounded result","body":[{"text":"**Measure** H_{2}O","level":0}],"figures":[{"file":"panel.png","source":"F","caption":"Fig. 3b · units"}],"sources":["F"],"notes":"Explain the comparison and uncertainty.","seconds":30}],"uncertainty":[],"changes":[]}
```
Order question → method → results → limits → conclusion within budget. Match each number, sign, group, n, unit and figure ID to its locator. Use original files or documented panel extractions. Add table as {"rows":[["Group","n"],["Example","4"]],"source":"F"} on a slide. Prefer title/body, or use slots keyed by exact idx. media_slot selects a free bay. Keep claims short. Set per-slide figure_count and table_count from the workorder independently of planned media, so omissions are caught. No raw $...$ math, invented data or stretched graphics.

For migration add starting (relative PPTX path). For a pure transfer with existing titles and notes, supply template, starting and slide_count only. Otherwise provide one row per original slide with claim, sources, optional layout and missing narration. Text, images, simple tables and notes transfer automatically. Inspect links, charts, groups and crops individually.

## 3 Build
Run `python "$A" build /input/case.json plan.json INPUT_ROOT /app/output --sheet /app/work/review.png`. Use plan.files {"pptx":"talk.pptx","pdf":"talk.pdf"} for mandated names. Map case field names via bindings (e.g. {"slides":"pages","file":"pptx"}), set other exact nested values in result_fields. Check original schema even if automatic checks pass.

## 4 Audit & fix
Scan the numbered sheet in reading order. Use alerts to locate pages in audit.json. Keep passing pages intact. Do not regenerate the entire deck for cosmetic preferences. Compare PPTX, PDF and every PNG against sources and template. Check citations, reading order, figure labels, font substitution, contrast, clipped text, empty placeholders, a:ea and notes. For collisions or overflow, select a wider layout, separate media, move detail into notes without losing evidence, rebuild in place and recheck. Preserve original files. Deliver result.json with original case_id, contract fields, status, sources, uncertainty and changes. Keep partial and explain unresolved limits. Never claim complete from structural checks alone.

### Source gate
Before build, map **each used tag** to a real, input-root-relative file and an exact locator; e.g. `"F":{"file":"paper.pdf","locator":"p. 6, Fig. 3b","page":6,"excerpt":"verbatim from p. 6"}`. The original `"paper.pdf p. 6 Fig. 3b"` shorthand remains supported. PDF/PPTX locators use 1-based physical page/slide numbers; for text, use a precise section/table. Confirm facts and figure labels independently: existence and optional exact excerpt are not scientific entailment. A missing file, out-of-range page, or mismatching excerpt remains partial. When the contract names a file, keep it instead of substituting a filename from the plan.

如果人读引用中的 PDF/PPTX 页号与结构化页码冲突，先对照原文修正，不接受任一方的自动覆盖。
