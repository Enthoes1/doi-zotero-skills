# DOI + Zotero Skills for Codex

This repository contains two reusable Codex skills:

- `skills/doi-to-zotero-word`
- `skills/reference-to-doi`

## Install

Use Codex `skill-installer`:

```bash
python3 /home/xinwen/.codex/skills/.system/skill-installer/scripts/install-skill-from-github.py \
  --repo <owner>/<repo> \
  --path skills/doi-to-zotero-word skills/reference-to-doi
```

Or install one skill only:

```bash
python3 /home/xinwen/.codex/skills/.system/skill-installer/scripts/install-skill-from-github.py \
  --repo <owner>/<repo> \
  --path skills/doi-to-zotero-word
```

## Skill Summary

- `doi-to-zotero-word`: converts DOI-annotated markdown/docx into Zotero-linked Word output.
- `reference-to-doi`: normalizes mixed citation/reference styles and resolves DOI before Zotero handoff.
