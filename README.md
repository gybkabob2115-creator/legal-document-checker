# Legal Document Checker

A small local, read-only DOCX formatting linter for legal and business documents. Documents stay on your machine; no cloud service or API key is required.

## Quick start

Requires Python 3.10+.

```sh
python -m pip install -r requirements.txt
python checker.py document.docx
python -m unittest -v
```

The JSON output lists mismatches and unresolved values by paragraph/run or section index. Exit codes: 0 = no findings in the checked scope, 1 = findings, 2 = input/read error. It checks A4 size, common margins (3 cm left, 2 cm elsewhere), Normal body paragraphs, Times New Roman 14 pt, justified alignment, 1.25 cm first-line indent, single spacing, and zero paragraph spacing. This is a sample formatting profile, not a universal legal requirement.

## Limits

Early version. It checks the main document Normal paragraphs and section geometry, not all Word rendering rules. Tables, headers, footers, theme fonts, complex script fonts, field content, and document defaults are not fully resolved. Unknown values are flagged, not treated as compliant. It does not check legal content, citations, filing requirements, or validity. Never upload real client documents to GitHub issues; use synthetic samples only.

## Contributing

Bug reports and improvements are welcome. Include the expected formatting, actual output and a synthetic minimal DOCX example. Run the tests before opening a PR. Future work: configurable profiles, richer style resolution and accessibility checks.

## По-русски

Локальная проверка оформления DOCX без передачи текста в интернет. Проверяет размеры страниц, поля и часть свойств основных абзацев. Не заменяет правовую экспертизу. Проект на ранней стадии.

MIT License.
