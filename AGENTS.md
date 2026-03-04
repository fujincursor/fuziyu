# AGENTS.md

## Cursor Cloud specific instructions

This repository is a **static HTML content project** (小学一年级寒假作业展示). It contains no build tools, no package managers, no test frameworks, and no runtime dependencies.

### Project structure

- `小学/一年级/寒假作业/雷锋小报/雷锋小报-展示/` — 雷锋小报 (Lei Feng Newsletter), 5 HTML pages + index
- `小学/一年级/寒假作业/三节三爱活动-展示/` — 三节三爱活动 (Three Conservation Three Love), 5 HTML pages + index

### Running the site

Serve files with any static HTTP server from the repo root:

```
python3 -m http.server 8080
```

Then open in browser:
- 雷锋小报: `http://localhost:8080/小学/一年级/寒假作业/雷锋小报/雷锋小报-展示/index.html`
- 三节三爱活动: `http://localhost:8080/小学/一年级/寒假作业/三节三爱活动-展示/index.html`

### Caveats

- File paths contain Chinese characters; when using `curl` or programmatic access, URL-encode the paths.
- No lint, test, or build commands exist — the project is pure static HTML/CSS with inline styles.
