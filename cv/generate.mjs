#!/usr/bin/env node
/**
 * Generate ATS-safe 1-page CVs from data.yaml (Jake's Resume–inspired layout)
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

// Jake's-inspired constants
const FONT = "Calibri";
const ACCENT = "1B3A4B"; // deep navy for rules + links
const MUTED = "444444";
const MARGIN = 792; // 0.55 inch
const CONTENT_WIDTH = 12240 - MARGIN * 2;
const RIGHT_TAB = CONTENT_WIDTH;

const SIZE = {
  name: 44, // 22pt
  section: 22, // 11pt
  title: 21, // 10.5pt
  body: 20, // 10pt
  contact: 18, // 9pt
  meta: 19, // 9.5pt
};

const sectionBorder = {
  bottom: { style: BorderStyle.SINGLE, size: 6, color: ACCENT, space: 1 },
};

const data = loadYaml(fs.readFileSync(DATA_PATH, "utf8"));

function includesVersion(entry, version) {
  return Array.isArray(entry.versions) && entry.versions.includes(version);
}

function pipeSep() {
  return new TextRun({ text: "  |  ", font: FONT, size: SIZE.contact, color: MUTED });
}

function navyLink(url, label, size = SIZE.contact) {
  return new ExternalHyperlink({
    link: url,
    children: [
      new TextRun({
        text: label,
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
    spacing: { before: 140, after: 48 },
    border: sectionBorder,
    children: [
      new TextRun({
        text,
        font: FONT,
        size: SIZE.section,
        bold: true,
        smallCaps: true,
        color: ACCENT,
      }),
    ],
  });
}

function contactLine(contact) {
  return new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { after: 60 },
    children: [
      new TextRun({ text: contact.phone, font: FONT, size: SIZE.contact }),
      pipeSep(),
      new TextRun({ text: contact.email, font: FONT, size: SIZE.contact }),
      pipeSep(),
      new TextRun({ text: contact.location, font: FONT, size: SIZE.contact }),
      pipeSep(),
      navyLink(contact.linkedin, contact.linkedin_label),
      pipeSep(),
      navyLink(contact.github, contact.github_label),
    ],
  });
}

/** Jake-style line 1: bold title …… dates (right) */
function roleTitleLine(title, dates) {
  return new Paragraph({
    spacing: { before: 72, after: 0 },
    tabStops: [{ type: TabStopType.RIGHT, position: RIGHT_TAB }],
    children: [
      new TextRun({ text: title, font: FONT, size: SIZE.title, bold: true }),
      new TextRun({ text: "\t", font: FONT, size: SIZE.meta }),
      new TextRun({ text: dates, font: FONT, size: SIZE.meta }),
    ],
  });
}

/** Jake-style line 2: italic org, location */
function roleMetaLine(org, location) {
  const parts = [];
  if (org) {
    parts.push(new TextRun({ text: org, font: FONT, size: SIZE.meta, italics: true }));
  }
  if (location) {
    if (parts.length) {
      parts.push(new TextRun({ text: ", ", font: FONT, size: SIZE.meta, italics: true }));
    }
    parts.push(
      new TextRun({ text: location, font: FONT, size: SIZE.meta, italics: true, color: MUTED })
    );
  }
  return new Paragraph({
    spacing: { before: 0, after: 24 },
    children: parts,
  });
}

function projectHeader(project) {
  const headerChildren = [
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
    headerChildren.push(
      new TextRun({
        text: `  |  ${project.stack}`,
        font: FONT,
        size: SIZE.meta,
        italics: true,
        color: MUTED,
      })
    );
  }
  return new Paragraph({
    spacing: { before: 72, after: 24 },
    children: headerChildren,
  });
}

function normalizeBullet(text) {
  if (typeof text === "string") return text;
  if (text && typeof text === "object") {
    const [k, v] = Object.entries(text)[0] || [];
    return v != null ? `${k}: ${v}` : String(text);
  }
  return String(text ?? "");
}

function bullet(text, ref) {
  return new Paragraph({
    numbering: { reference: ref, level: 0 },
    spacing: { after: 16 },
    children: [new TextRun({ text: normalizeBullet(text), font: FONT, size: SIZE.body })],
  });
}

/** Bold the category label before the first colon */
function skillsBlock(lines) {
  return lines.map((line) => {
    const idx = line.indexOf(":");
    const children =
      idx === -1
        ? [new TextRun({ text: line, font: FONT, size: SIZE.body })]
        : [
            new TextRun({
              text: line.slice(0, idx + 1),
              font: FONT,
              size: SIZE.body,
              bold: true,
            }),
            new TextRun({
              text: line.slice(idx + 1),
              font: FONT,
              size: SIZE.body,
            }),
          ];
    return new Paragraph({
      spacing: { after: 16 },
      children,
    });
  });
}

function buildEducation(version) {
  const edu = data.education;
  const courses = data.coursework[version] || [];
  return [
    sectionHeading("Education"),
    // Line 1: school …… dates (Jake often puts school bold on left)
    new Paragraph({
      spacing: { before: 60, after: 0 },
      tabStops: [{ type: TabStopType.RIGHT, position: RIGHT_TAB }],
      children: [
        new TextRun({ text: edu.school, font: FONT, size: SIZE.title, bold: true }),
        new TextRun({ text: "\t", font: FONT, size: SIZE.meta }),
        new TextRun({ text: edu.dates, font: FONT, size: SIZE.meta }),
      ],
    }),
    // Line 2: degree (italic) + location
    new Paragraph({
      spacing: { before: 0, after: 16 },
      children: [
        new TextRun({ text: edu.degree, font: FONT, size: SIZE.meta, italics: true }),
        new TextRun({
          text: `  ·  ${edu.location}`,
          font: FONT,
          size: SIZE.meta,
          italics: true,
          color: MUTED,
        }),
      ],
    }),
    new Paragraph({
      spacing: { after: 8 },
      children: [
        new TextRun({ text: "CGPA: ", font: FONT, size: SIZE.body, bold: true }),
        new TextRun({ text: edu.gpa, font: FONT, size: SIZE.body }),
      ],
    }),
    new Paragraph({
      spacing: { after: 20 },
      children: [
        new TextRun({ text: "Relevant Coursework: ", font: FONT, size: SIZE.body, bold: true }),
        new TextRun({ text: courses.join("; "), font: FONT, size: SIZE.body }),
      ],
    }),
  ];
}

function buildExperience(version, bulletRef) {
  const jobs = data.experience.filter((e) => includesVersion(e, version));
  if (!jobs.length) return [];
  const out = [sectionHeading("Experience")];
  for (const job of jobs) {
    out.push(roleTitleLine(job.title, job.dates));
    out.push(roleMetaLine(job.org, job.location));
    for (const b of job.bullets) out.push(bullet(b, bulletRef));
  }
  return out;
}

function buildProjects(version, bulletRef) {
  const projects = data.projects.filter((p) => includesVersion(p, version));
  if (!projects.length) return [];
  const out = [sectionHeading("Projects")];
  for (const project of projects) {
    out.push(projectHeader(project));
    for (const b of project.bullets) out.push(bullet(b, bulletRef));
  }
  return out;
}

function buildSkills(version) {
  const lines = data.skills[version] || [];
  if (!lines.length) return [];
  return [sectionHeading("Skills"), ...skillsBlock(lines)];
}

function buildDocument(versionKey) {
  const version = data.versions[versionKey];
  const contact = data.contact;
  const expRef = `bullets-exp-${versionKey}`;
  const projRef = `bullets-proj-${versionKey}`;

  const sectionBuilders = {
    experience: () => buildExperience(versionKey, expRef),
    projects: () => buildProjects(versionKey, projRef),
    skills: () => buildSkills(versionKey),
  };

  const children = [
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { after: 20 },
      children: [
        new TextRun({
          text: contact.name,
          font: FONT,
          size: SIZE.name,
          bold: true,
          smallCaps: true,
          color: ACCENT,
        }),
      ],
    }),
    contactLine(contact),
    ...buildEducation(versionKey),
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
  const result = spawnSync(cmd, ["--version"], { encoding: "utf8" });
  // soffice/libreoffice may exit non-zero for --version on some builds; presence of a path matters more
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
  // Fallback: \\wsl$\Distro\path — Word often accepts this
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
    const doc = buildDocument(versionKey);
    const outPath = path.join(__dirname, cfg.output);
    const buffer = await Packer.toBuffer(doc);
    fs.writeFileSync(outPath, buffer);
    console.log(`Wrote ${outPath}`);
    const pdfPath = docxToPdf(outPath);
    console.log(`Wrote ${pdfPath}`);
  }
}

main().catch((err) => {
  console.error(err);
  process.exit(1);
});
