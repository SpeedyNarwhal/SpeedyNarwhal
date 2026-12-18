#!/usr/bin/env node
/**
 * Generate ATS-safe 1-page CVs from data.yaml (EN + FR).
 * Visual style matches Laurier’s EN 2026–27 CV template (Arial, blue headers).
 * Usage: node generate.mjs
 */
import fs from "fs";
import path from "path";
import { fileURLToPath } from "url";
import { execFileSync, spawnSync } from "child_process";
import { load as loadYaml } from "js-yaml";
import {
  AlignmentType,
  BorderStyle,
  Document,
  ExternalHyperlink,
  LevelFormat,
  Packer,
  Paragraph,
  TabStopType,
  TextRun,
} from "docx";

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const DATA_PATH = path.join(__dirname, "data.yaml");

const FONT = "Arial";
const ACCENT = "1F4E79";
const MUTED = "444444";
const MARGIN = 720;
const CONTENT_WIDTH = 12240 - MARGIN * 2;
const RIGHT_TAB = CONTENT_WIDTH;

const SIZE = {
  name: 46,
  subtitle: 21,
  section: 21,
  title: 20,
  body: 19,
  contact: 18,
  meta: 18,
  summary: 19,
};

const sectionBorder = {
  bottom: { style: BorderStyle.SINGLE, size: 8, color: ACCENT, space: 1 },
};

const data = loadYaml(fs.readFileSync(DATA_PATH, "utf8"));
const LOCALES = data.locales || ["en", "fr"];

/** Resolve bilingual leaves: string | { en, fr } */
function t(value, locale) {
  if (value == null) return "";
  if (typeof value === "string" || typeof value === "number") return String(value);
  if (typeof value === "object") {
    if (value[locale] != null) return String(value[locale]);
    if (value.en != null) return String(value.en);
    if (value.fr != null) return String(value.fr);
  }
  return String(value);
}

function label(key, locale) {
  return t(data.labels?.[key], locale);
}

function includesVersion(entry, version) {
  return Array.isArray(entry.versions) && entry.versions.includes(version);
}

function pipeSep(size = SIZE.contact) {
  return new TextRun({ text: "  |  ", font: FONT, size, color: MUTED });
}

function accentLink(url, labelText, size = SIZE.contact) {
  return new ExternalHyperlink({
    link: url,
    children: [
      new TextRun({
        text: labelText,
        font: FONT,
        size,
        color: ACCENT,
        underline: {},
      }),
    ],
  });
}

function sectionHeading(text) {
  return new Paragraph({
    spacing: { before: 120, after: 40 },
    border: sectionBorder,
    children: [
      new TextRun({
        text: text.toUpperCase(),
        font: FONT,
        size: SIZE.section,
        bold: true,
        color: ACCENT,
      }),
    ],
  });
}

function contactLine(contact) {
  return new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { after: 20 },
    children: [
      new TextRun({ text: contact.email, font: FONT, size: SIZE.contact }),
      pipeSep(),
      new TextRun({ text: contact.phone, font: FONT, size: SIZE.contact }),
      pipeSep(),
      new TextRun({ text: contact.location, font: FONT, size: SIZE.contact }),
    ],
  });
}

function linksLine(contact) {
  return new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { after: 60 },
    children: [
      accentLink(contact.linkedin, contact.linkedin_label),
      pipeSep(),
      accentLink(contact.github, contact.github_label),
    ],
  });
}

function summaryBlock(versionKey, locale) {
  const text = t(data.summary?.[versionKey], locale);
  if (!text) return [];
  return [
    sectionHeading(label("summary", locale)),
    new Paragraph({
      spacing: { before: 40, after: 40 },
      children: [
        new TextRun({
          text: text.replace(/\s+/g, " ").trim(),
          font: FONT,
          size: SIZE.summary,
        }),
      ],
    }),
  ];
}

function roleTitleLine(title, dates) {
  return new Paragraph({
    spacing: { before: 64, after: 0 },
    tabStops: [{ type: TabStopType.RIGHT, position: RIGHT_TAB }],
    children: [
      new TextRun({ text: title, font: FONT, size: SIZE.title, bold: true }),
      new TextRun({ text: "\t", font: FONT, size: SIZE.meta }),
      new TextRun({ text: dates, font: FONT, size: SIZE.meta }),
    ],
  });
}

function roleMetaLine(org, location) {
  const meta = [org, location].filter(Boolean).join(", ");
  return new Paragraph({
    spacing: { before: 0, after: 20 },
    children: [new TextRun({ text: meta, font: FONT, size: SIZE.meta, italics: true })],
  });
}

function projectHeader(project) {
  const children = [
    new ExternalHyperlink({
      link: project.url,
      children: [
        new TextRun({
          text: project.name,
          font: FONT,
          size: SIZE.title,
          bold: true,
          color: ACCENT,
          underline: {},
        }),
      ],
    }),
  ];
  if (project.stack) {
    children.push(
      new TextRun({
        text: `  |  ${project.stack}`,
        font: FONT,
        size: SIZE.meta,
        color: MUTED,
      })
    );
  }
  return new Paragraph({
    spacing: { before: 64, after: 20 },
    children,
  });
}

function bullet(text, ref) {
  return new Paragraph({
    numbering: { reference: ref, level: 0 },
    spacing: { after: 12 },
    children: [new TextRun({ text, font: FONT, size: SIZE.body })],
  });
}

function skillsBlock(lines, locale) {
  if (!lines?.length) return [];
  const resolved = lines.map((line) => t(line, locale));
  const mid = Math.ceil(resolved.length / 2);
  const rows = [resolved.slice(0, mid), resolved.slice(mid)].filter((r) => r.length);

  return rows.map((row, rowIdx) => {
    const children = [];
    row.forEach((line, i) => {
      if (i > 0) children.push(pipeSep(SIZE.body));
      const idx = line.indexOf(":");
      if (idx === -1) {
        children.push(new TextRun({ text: line, font: FONT, size: SIZE.body }));
      } else {
        children.push(
          new TextRun({
            text: line.slice(0, idx + 1),
            font: FONT,
            size: SIZE.body,
            bold: true,
          })
        );
        children.push(new TextRun({ text: line.slice(idx + 1), font: FONT, size: SIZE.body }));
      }
    });
    return new Paragraph({
      spacing: { before: rowIdx === 0 ? 40 : 8, after: 8 },
      children,
    });
  });
}

function buildEducation(version, locale) {
  const edu = data.education;
  const cw = data.coursework[version] || {};
  const completed = (cw.completed || []).map((c) => t(c, locale));
  const inProgress = (cw.in_progress || []).map((c) => t(c, locale));

  let courseworkText = completed.join(", ");
  if (inProgress.length) {
    courseworkText += `; ${label("in_progress", locale)}: ${inProgress.join(", ")}`;
  }

  return [
    sectionHeading(label("education", locale)),
    new Paragraph({
      spacing: { before: 48, after: 0 },
      tabStops: [{ type: TabStopType.RIGHT, position: RIGHT_TAB }],
      children: [
        new TextRun({
          text: t(edu.school, locale),
          font: FONT,
          size: SIZE.title,
          bold: true,
        }),
        new TextRun({ text: "\t", font: FONT, size: SIZE.meta }),
        new TextRun({ text: t(edu.dates, locale), font: FONT, size: SIZE.meta }),
      ],
    }),
    new Paragraph({
      spacing: { before: 0, after: 0 },
      children: [
        new TextRun({
          text: t(edu.location, locale),
          font: FONT,
          size: SIZE.meta,
          italics: true,
        }),
      ],
    }),
    new Paragraph({
      spacing: { before: 0, after: 8 },
      children: [
        new TextRun({ text: t(edu.degree, locale), font: FONT, size: SIZE.body }),
      ],
    }),
    new Paragraph({
      spacing: { after: 8 },
      children: [
        new TextRun({
          text: label("cgpa", locale),
          font: FONT,
          size: SIZE.body,
          bold: true,
        }),
        new TextRun({ text: edu.gpa, font: FONT, size: SIZE.body }),
      ],
    }),
    new Paragraph({
      spacing: { after: 20 },
      children: [
        new TextRun({
          text: label("coursework", locale),
          font: FONT,
          size: SIZE.body,
          bold: true,
        }),
        new TextRun({ text: courseworkText, font: FONT, size: SIZE.body }),
      ],
    }),
  ];
}

function buildExperience(version, locale, bulletRef) {
  const jobs = data.experience.filter((e) => includesVersion(e, version));
  if (!jobs.length) return [];
  const out = [sectionHeading(label("experience", locale))];
  for (const job of jobs) {
    out.push(roleTitleLine(t(job.title, locale), t(job.dates, locale)));
    out.push(roleMetaLine(t(job.org, locale), t(job.location, locale)));
    for (const b of job.bullets) out.push(bullet(t(b, locale), bulletRef));
  }
  return out;
}

function buildProjects(version, locale, bulletRef) {
  const projects = data.projects.filter((p) => includesVersion(p, version));
  if (!projects.length) return [];
  const out = [sectionHeading(label("projects", locale))];
  for (const project of projects) {
    out.push(projectHeader(project));
    for (const b of project.bullets) out.push(bullet(t(b, locale), bulletRef));
  }
  return out;
}

function buildSkills(version, locale) {
  const lines = data.skills[version] || [];
  if (!lines.length) return [];
  return [sectionHeading(label("skills", locale)), ...skillsBlock(lines, locale)];
}

function buildDocument(versionKey, locale) {
  const version = data.versions[versionKey];
  const contact = data.contact;
  const subtitle = t(data.subtitle?.[versionKey], locale);
  const expRef = `bullets-exp-${versionKey}-${locale}`;
  const projRef = `bullets-proj-${versionKey}-${locale}`;

  const sectionBuilders = {
    experience: () => buildExperience(versionKey, locale, expRef),
    projects: () => buildProjects(versionKey, locale, projRef),
    skills: () => buildSkills(versionKey, locale),
  };

  const children = [
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { after: 8 },
      children: [
        new TextRun({
          text: contact.name.toUpperCase(),
          font: FONT,
          size: SIZE.name,
          bold: true,
        }),
      ],
    }),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { after: 16 },
      children: [
        new TextRun({
          text: subtitle.toUpperCase(),
          font: FONT,
          size: SIZE.subtitle,
          bold: true,
          color: ACCENT,
        }),
      ],
    }),
    contactLine(contact),
    linksLine(contact),
    ...summaryBlock(versionKey, locale),
    ...buildEducation(versionKey, locale),
  ];

  for (const section of version.sections) {
    children.push(...sectionBuilders[section]());
  }

  return new Document({
    styles: {
      default: {
        document: {
          run: { font: FONT, size: SIZE.body },
        },
      },
    },
    numbering: {
      config: [
        {
          reference: expRef,
          levels: [
            {
              level: 0,
              format: LevelFormat.BULLET,
              text: "•",
              alignment: AlignmentType.LEFT,
              style: {
                paragraph: {
                  indent: { left: 288, hanging: 144 },
                },
              },
            },
          ],
        },
        {
          reference: projRef,
          levels: [
            {
              level: 0,
              format: LevelFormat.BULLET,
              text: "•",
              alignment: AlignmentType.LEFT,
              style: {
                paragraph: {
                  indent: { left: 288, hanging: 144 },
                },
              },
            },
          ],
        },
      ],
    },
    sections: [
      {
        properties: {
          page: {
            size: { width: 12240, height: 15840 },
            margin: {
              top: MARGIN,
              right: MARGIN,
              bottom: MARGIN,
              left: MARGIN,
            },
          },
        },
        children,
      },
    ],
  });
}

function which(cmd) {
  const finder = spawnSync(process.platform === "win32" ? "where" : "which", [cmd], {
    encoding: "utf8",
  });
  return finder.status === 0 ? finder.stdout.trim().split(/\r?\n/)[0] : null;
}

function wslPathToWindows(posixPath) {
  const resolved = path.resolve(posixPath);
  const m = resolved.match(/^\/mnt\/([a-z])\/(.*)$/i);
  if (m) {
    return `${m[1].toUpperCase()}:\\${m[2].replace(/\//g, "\\")}`;
  }
  const distro = (process.env.WSL_DISTRO_NAME || "Ubuntu").replace(/[^A-Za-z0-9._-]/g, "");
  return `\\\\wsl$\\${distro}${resolved.replace(/\//g, "\\")}`;
}

function convertWithLibreOffice(docxPath, outDir) {
  const soffice = which("soffice") || which("libreoffice");
  if (!soffice) return false;
  execFileSync(
    soffice,
    ["--headless", "--nologo", "--nofirststartwizard", "--convert-to", "pdf", "--outdir", outDir, docxPath],
    { stdio: "inherit" }
  );
  return true;
}

function convertWithWordCom(docxPath, pdfPath) {
  if (!which("powershell.exe") && !which("powershell")) {
    return false;
  }
  const ps = which("powershell.exe") || which("powershell");
  const winDocx = wslPathToWindows(docxPath);
  const winPdf = wslPathToWindows(pdfPath);
  const script = `
$ErrorActionPreference = 'Stop'
$word = New-Object -ComObject Word.Application
$word.Visible = $false
$word.DisplayAlerts = 0
try {
  $doc = $word.Documents.Open('${winDocx.replace(/'/g, "''")}')
  $pdf = '${winPdf.replace(/'/g, "''")}'
  $doc.SaveAs([ref]$pdf, [ref]17)
  $doc.Close([ref]$false)
} finally {
  $word.Quit()
  [System.Runtime.InteropServices.Marshal]::ReleaseComObject($word) | Out-Null
}
`;
  execFileSync(ps, ["-NoProfile", "-Command", script], { stdio: "inherit" });
  return fs.existsSync(pdfPath);
}

function docxToPdf(docxPath) {
  const outDir = path.dirname(docxPath);
  const pdfPath = docxPath.replace(/\.docx$/i, ".pdf");
  if (convertWithLibreOffice(docxPath, outDir)) {
    if (!fs.existsSync(pdfPath)) {
      throw new Error(`LibreOffice ran but PDF missing: ${pdfPath}`);
    }
    return pdfPath;
  }
  if (convertWithWordCom(docxPath, pdfPath)) {
    return pdfPath;
  }
  throw new Error(
    "Could not convert DOCX to PDF. Install LibreOffice (soffice) or use Windows Word (powershell.exe) in WSL."
  );
}

async function main() {
  for (const versionKey of Object.keys(data.versions)) {
    const cfg = data.versions[versionKey];
    for (const locale of LOCALES) {
      const outName = typeof cfg.output === "string" ? cfg.output : cfg.output[locale];
      if (!outName) {
        throw new Error(`Missing output for ${versionKey}/${locale}`);
      }
      const doc = buildDocument(versionKey, locale);
      const outPath = path.join(__dirname, outName);
      const buffer = await Packer.toBuffer(doc);
      fs.writeFileSync(outPath, buffer);
      console.log(`Wrote ${outPath}`);
      const pdfPath = docxToPdf(outPath);
      console.log(`Wrote ${pdfPath}`);
    }
  }
}

main().catch((err) => {
  console.error(err);
  process.exit(1);
});
