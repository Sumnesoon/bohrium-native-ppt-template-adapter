---
name: native-ppt-template-adapter
description: Create an editable academic talk from scientific material or migrate an existing PPTX into an actual target template. Use for native master, layout, evidence and export requirements.
---

Read case.json, task.md and actual materials. Record audience, timing, language, count, required figures and exact deliverable schema. Work in /app/work. Set S=/skills/weekly-skill. Use input paths relative to a single root. Keep outputs separate.

1. Inspect: `python "$S/adapt.py" inspect TEMPLATE [--starting OLD]`. Indices refer to instantiated master/layout/slot IDs, coordinates in points. Pin mandatory master and layout together. Otherwise omit both for automatic selection.
2. Plan: write plan.json. For faithful migration of titled slides with notes use `{"template":"target.pptx","starting":"old.pptx","slide_count":5}` (example only). Add slides in original order for required claims, primary locators or missing notes. For generation use one claim per page with traceable figures, units, n, uncertainty and limitations. Example:
```json
{"template":"target.pptx","slide_count":1,"source_map":{"F":"paper.pdf p.6 Fig.3b"},"slides":[{"title":"Bounded finding","body":[{"text":"**Measure** H_{2}O","level":0}],"sources":["F"],"notes":"Explain the comparison.","seconds":30,"figure_count":1,"figures":[{"file":"panel.png","source":"F","caption":"Fig. 3b · units"}]}]}
```
Add table as {"rows":[["Group","n"],["Example","4"]],"source":"F"}. Set figure_count/table_count/chart_count independently from the workorder. Use original panels. Match required_figures by file or ID. Never paginate a timed, fixed-count or migration task. See SUBMISSION.md for optional settings.
3. Build: `python "$S/adapt.py" build /input/case.json plan.json INPUT_ROOT /app/output --sheet review.png`. Map case fields via bindings (e.g. {"slides":"pages","file":"pptx"}), files (pptx/pdf names) and result_fields for other values.
4. Check inspection.json and every rendered page against sources. After any external edit run `python "$S/audit.py" TEMPLATE DECK --pdf PDF --ledger /app/output/audit.json --out recheck.json`. Resolve FAIL, review WARN. Exit 1 means unresolved, 2 invalid invocation. Keep partial with reasons if blocked. Confirm original case_id, exact contract, real editable objects, notes, sources, uncertainty, changes and matching PDF/PNGs before accepting complete. Never invent data or previews.
