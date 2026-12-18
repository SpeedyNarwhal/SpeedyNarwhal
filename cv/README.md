# CV generator

Visual style matches Laurier’s EN 2026–27 CV template (Arial, blue section headers, summary + subtitle, compact skills).

English and French strings live in [`data.yaml`](data.yaml) as `{ en, fr }` leaves. Edit that file, then:

```bash
node generate.mjs
```

## Outputs (4 CVs × DOCX + PDF)

| File | Use |
|---|---|
| [`Laurier_Lefebvre_CV_AIML.pdf`](Laurier_Lefebvre_CV_AIML.pdf) | AI/ML — English (linked on profile README) |
| [`Laurier_Lefebvre_CV_AIML_FR.pdf`](Laurier_Lefebvre_CV_AIML_FR.pdf) | AI/ML — French (linked on profile README) |
| [`Laurier_Lefebvre_CV_Software.pdf`](Laurier_Lefebvre_CV_Software.pdf) | Software — English (optional; not on profile README) |
| [`Laurier_Lefebvre_CV_Software_FR.pdf`](Laurier_Lefebvre_CV_Software_FR.pdf) | Software — French (optional; not on profile README) |

Matching `.docx` files are generated beside each PDF.

PDF conversion uses LibreOffice (`soffice`) when available, otherwise Word via `powershell.exe` on WSL/Windows.

Tag experience/projects with `versions: [software]`, `[aiml]`, or both. Empty `versions: []` hides an entry.

Quote bullet strings that contain colons (e.g. `Magic: The Gathering`) inside the `en`/`fr` values.
