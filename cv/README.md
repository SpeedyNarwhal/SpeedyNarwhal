# CV generator

Visual style matches Laurier’s EN 2026–27 CV template (Arial, blue section headers, summary + subtitle, compact skills).

Edit [`data.yaml`](data.yaml), then regenerate both one-page CVs:

```bash
node generate.mjs
```

Outputs (DOCX + PDF for each):

- [`Laurier_Lefebvre_CV_Software.pdf`](Laurier_Lefebvre_CV_Software.pdf) / [`.docx`](Laurier_Lefebvre_CV_Software.docx) — software engineering focus
- [`Laurier_Lefebvre_CV_AIML.pdf`](Laurier_Lefebvre_CV_AIML.pdf) / [`.docx`](Laurier_Lefebvre_CV_AIML.docx) — AI / ML focus

PDF conversion uses LibreOffice (`soffice`) when available, otherwise Word via `powershell.exe` on WSL/Windows.

Tag entries with `versions: [software]`, `[aiml]`, or both. Empty `versions: []` hides an entry.

Quote bullet strings that contain colons (e.g. `Magic: The Gathering`), or YAML will split them.

Requires Node.js and `npm install` in this folder (dependencies: `docx`, `js-yaml`).
