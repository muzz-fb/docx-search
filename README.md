# docx-search

Parse a Microsoft `.docx` file and produce an XML document listing every paragraph.

## Requirements

- Python 3.10+ (uses `X | Y` type syntax)
- No third-party dependencies

## CLI

```sh
python3 docx_to_xml.py input.docx output.xml
```

Writes a file of the form:

```xml
<?xml version='1.0' encoding='utf-8'?>
<document>
  <paragraph>First paragraph text.</paragraph>
  <paragraph>Second paragraph text.</paragraph>
  <paragraph />
  <paragraph>Fourth paragraph.</paragraph>
</document>
```

## Library

```python
from docx_to_xml import parse_docx

root = parse_docx("input.docx")   # xml.etree.ElementTree.Element
for p in root:
    print(p.text or "")
```

`parse_docx` returns the in-memory DOM tree; callers can serialize it, mutate it,
or feed it into other XML tools.

The parser is split per WordprocessingML element so each layer is independently
testable and extendable:

| Function          | Input                 | Output                            |
| ----------------- | --------------------- | --------------------------------- |
| `parse_docx`      | `.docx` path          | `<document>` `Element`            |
| `parse_body`      | `w:body`/`w:document` | `<document>` `Element`            |
| `parse_paragraph` | `w:p`                 | `<paragraph>` `Element`           |
| `parse_run`       | `w:r`                 | `str` (text + tabs + breaks)      |
| `parse_text`      | `w:t`                 | `str`                             |

## Tests

```sh
python3 -m unittest
```

### Coverage

The project is held to **100 % line + branch coverage** on `docx_to_xml.py`.
`.coveragerc` enforces this via `fail_under = 100`.

```sh
python3 -m pip install coverage           # one-time, e.g. inside a venv
python3 -m coverage run -m unittest
python3 -m coverage report
```

## Roadmap

- Paragraph style / heading metadata
- Tables, headers, footers, footnotes
- Full-text search over the produced XML (the namesake feature)
