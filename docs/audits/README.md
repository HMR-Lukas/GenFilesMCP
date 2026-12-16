# Audit archive

These German reports describe the code at the time of each review. Recommendations and test totals may have changed since then.

| Review | Scope |
| --- | --- |
| [Initial assessment](2026-12-15-genfiles.md) | Word capabilities and comparison with ChatGPT |
| [Phase 3 follow-up](2026-12-15-phase-3.md) | Remaining gaps and operational risks before Phase 4 |
| [Excel assessment](2026-12-16-excel.md) | XLSX capabilities, ChatGPT comparison and implementation priorities |
| [Excel after Phase 5](2026-12-16-excel-phase-5.md) | Six findings, [audit script](check_excel.py) and [rendered preview](2026-12-16-excel-preview.png) |

The [original audit script](check_word.py) uses in-memory samples. Run it from the project root with `python -m docs.audits.check_word` in the project environment. For the current test suite use the [development setup](../installation.md#local-development).

[Current documentation](../README.md)
