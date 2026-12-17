# Core tests

From the Skill root:

```bash
python -m unittest discover -s tests -v
```

These tests exercise pure helpers, contract detection, evidence entries, a two-slide build, and deck diffing. They use synthetic data written to a temporary directory and do not require network or Office. Rendering is intentionally not required; use `example/README.md` for an end-to-end render/audit run on a machine with LibreOffice or PowerPoint.
