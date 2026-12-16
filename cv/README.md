# CV generator

Jake’s Resume–inspired layout (single column, small-caps sections, two-line entries, navy accent) — ATS-safe.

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

The previous Word CV is archived under [`archive/`](archive/).

Requires Node.js and `npm install` in this folder (dependencies: `docx`, `js-yaml`).
