## Cursor Cloud specific instructions

This is a **static content repository** (no build tools, no package managers, no tests, no linting). It contains HTML and Markdown files for Chinese elementary school homework (小学一年级寒假作业).

### Repository structure

- `小学/一年级/寒假作业/三节三爱活动-展示/` — "三节三爱" activity showcase (5 HTML plans + index)
- `小学/一年级/寒假作业/雷锋小报/雷锋小报-展示/` — Lei Feng newsletter showcase (5 HTML newsletters + index)
- `小学/一年级/寒假作业/*.md` — Assignment descriptions and AI prompt templates

### Running the site

Serve via Python's built-in HTTP server from the workspace root:

```
python3 -m http.server 8080 --directory /workspace
```

Then open in browser:
- 三节三爱活动: `http://localhost:8080/小学/一年级/寒假作业/三节三爱活动-展示/index.html`
- 雷锋小报: `http://localhost:8080/小学/一年级/寒假作业/雷锋小报/雷锋小报-展示/index.html`

### Notes

- No dependencies to install, no build step, no tests, no linting.
- All HTML files are self-contained (inline CSS, no JavaScript, no external resources).
- URLs with Chinese characters must be percent-encoded when used in curl/scripts.
