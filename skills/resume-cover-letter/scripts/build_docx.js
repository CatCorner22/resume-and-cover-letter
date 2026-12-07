#!/usr/bin/env node
// Build a parse-safe Word file (cover letter or resume) from a JSON spec.
// Usage: node build_docx.js spec.json out.docx
// Uses the npm package "docx" pinned in package.json when installed; falls back automatically
// to build_docx.py (Python standard library only) when node_modules is absent or offline.
//
// Spec:
// {
//   "page": "letter" | "a4",          // default letter (US)
//   "margin_inches": 1,                // 0.75 to 1; never below 0.75 (0.5 for a federal resume)
//   "federal": true,                   // optional: a federal resume; its margin floor is 0.5 inch (OPM)
//   "font": "Calibri",                 // a system font: Calibri, Arial, Georgia
//   "size_pt": 11,                     // body size, 10 to 12
//   "title": "Resume: Jane Doe",       // file metadata
//   "author": "Jane Doe",
//   "blocks": [
//     {"type": "name", "text": "Jane Doe"},
//     {"type": "line", "text": "City, ST · phone · email", "bold": false},
//     {"type": "heading", "text": "Summary"},
//     {"type": "paragraph", "text": "Plain text"},
//     {"type": "paragraph", "runs": [{"text": "Bold lead:", "bold": true}, {"text": " rest"}]},
//     {"type": "bullet", "text": "One achievement"},
//     {"type": "role", "title": "Director of X", "dates": "March 2015 – May 2022",
//      "org": "Employer (optional)", "location": "City, ST (optional)",
//      "hours": "40 hours per week (optional)", "series_grade": "GS-0343-12 (optional)"},
//         "employer" and "company" are accepted as other names for "org".
//     {"type": "spacer"}
//   ]
// }
// Every block also takes "after" (points of space below) and "keep_next" (true/false).
// All text goes in the body of the page: no header, footer, table, text box, or column.
// A field that the builder does not know stops the build (exit 2): a misspelled field
// would otherwise drop its text from the file without a word.

const fs = require('fs');
const nodePath = require('path');
const { spawnSync } = require('child_process');
let docx;
try { docx = require('docx'); } catch (e) {
  const pyBuilder = nodePath.join(__dirname, 'build_docx.py');
  if (fs.existsSync(pyBuilder)) {
    const res = spawnSync('python3', ['-I', pyBuilder, ...process.argv.slice(2)], { stdio: 'inherit' });
    if (res.status !== null) process.exit(res.status);
  }
  console.error('The npm package "docx" is missing. Run "npm ci" in the scripts folder; package.json pins the version.');
  process.exit(2);
}
// The version of "docx" that loaded, and the version that package.json pins.
function loadedDocxVersion() {
  try {
    let dir = nodePath.dirname(require.resolve('docx'));
    for (let i = 0; i < 6; i++) {
      const file = nodePath.join(dir, 'package.json');
      if (fs.existsSync(file)) {
        const data = JSON.parse(fs.readFileSync(file, 'utf8'));
        if (data.name === 'docx') return data.version;
      }
      dir = nodePath.dirname(dir);
    }
  } catch (e) { /* unknown */ }
  return null;
}
let pinnedDocxVersion = null;
try {
  pinnedDocxVersion = JSON.parse(fs.readFileSync(nodePath.join(__dirname, 'package.json'), 'utf8')).dependencies.docx;
} catch (e) { /* no package.json beside this script */ }
const docxVersion = loadedDocxVersion();
if (docxVersion && pinnedDocxVersion && docxVersion !== pinnedDocxVersion) {
  console.error(`Warning: "docx" ${docxVersion} loaded; package.json pins ${pinnedDocxVersion}. Run "npm ci" in the scripts folder.`);
}
const { Document, Packer, Paragraph, TextRun, LevelFormat, AlignmentType } = docx;

const [, , specPath, outPath] = process.argv;
if (!specPath || !outPath) { console.error('Usage: node build_docx.js spec.json out.docx'); process.exit(2); }
const spec = JSON.parse(fs.readFileSync(specPath, 'utf8'));

const FONT = spec.font || 'Calibri';
const SZ = Math.round((spec.size_pt || 11) * 2);
if (SZ < 20) console.error('Warning: body text below 10 point is hard to read.');
const margin = Math.round((spec.margin_inches ?? 1) * 1440);
if (margin < (spec.federal ? 720 : 1080)) {
  console.error(`Warning: margins below ${spec.federal ? '0.5' : '0.75'} inch. Cut words instead.`);
}
const page = spec.page === 'a4' ? { width: 11906, height: 16838 } : { width: 12240, height: 15840 };
const pt = (n) => Math.round(n * 20);

function runsOf(b, base = {}) {
  const list = b.runs || [{ text: b.text || '' }];
  return list.map(r => new TextRun({
    text: r.text, font: FONT, size: r.size_pt ? Math.round(r.size_pt * 2) : (base.size ?? SZ),
    bold: !!(r.bold ?? base.bold), italics: !!r.italic,
  }));
}
function para(children, o = {}) {
  return new Paragraph({
    children, keepNext: !!o.keepNext,
    spacing: { before: pt(o.before ?? 0), after: pt(o.after ?? 6), line: 252 },
    ...(o.numbering ? { numbering: o.numbering } : {}),
  });
}

const COMMON = ['type', 'after', 'keep_next'];
const TEXT = ['text', 'runs'];
const FIELDS = {
  name: TEXT, line: [...TEXT, 'bold'], heading: TEXT, paragraph: TEXT, bullet: TEXT,
  role: ['title', 'dates', 'org', 'employer', 'company', 'location', 'hours', 'series_grade'], spacer: [],
};
const SPEC_FIELDS = ['page', 'margin_inches', 'federal', 'font', 'size_pt', 'title', 'author', 'blocks'];
const RUN_FIELDS = ['text', 'bold', 'italic', 'size_pt'];
const problems = [];
for (const k of Object.keys(spec)) if (!SPEC_FIELDS.includes(k)) problems.push(`spec: unknown field "${k}"`);
(spec.blocks || []).forEach((b, i) => {
  const allowed = FIELDS[b.type];
  if (!allowed) { problems.push(`block ${i + 1}: unknown block type "${b.type}"`); return; }
  for (const k of Object.keys(b)) {
    if (!COMMON.includes(k) && !allowed.includes(k)) {
      problems.push(`block ${i + 1} (${b.type}): unknown field "${k}"; allowed: ${allowed.join(', ') || 'none'}`);
    }
  }
  for (const r of b.runs || []) {
    for (const k of Object.keys(r)) if (!RUN_FIELDS.includes(k)) problems.push(`block ${i + 1} (${b.type}): unknown run field "${k}"`);
  }
  if (b.type === 'role' && !b.title) problems.push(`block ${i + 1} (role): "title" is missing`);
  if (b.type === 'role' && [b.org, b.employer, b.company].filter(Boolean).length > 1) {
    problems.push(`block ${i + 1} (role): give the employer once, as "org"`);
  }
  if (TEXT.every(k => allowed.includes(k)) && !b.text && !(b.runs || []).length) {
    problems.push(`block ${i + 1} (${b.type}): no text`);
  }
});
if (problems.length) {
  console.error('The spec has problems; nothing was built:\n  ' + problems.join('\n  '));
  process.exit(2);
}

const out = [];
for (const b of spec.blocks || []) {
  const after = b.after;
  switch (b.type) {
    case 'name':
      out.push(para(runsOf(b, { bold: true, size: SZ + 6 }), { after: after ?? 2 })); break;
    case 'line':
      out.push(para(runsOf(b, { bold: !!b.bold }), { after: after ?? 4, keepNext: b.keep_next })); break;
    case 'heading':
      out.push(para(runsOf(b, { bold: true, size: SZ + 2 }), { before: 9, after: after ?? 3, keepNext: true })); break;
    case 'paragraph':
      out.push(para(runsOf(b), { after: after ?? 8, keepNext: b.keep_next })); break;
    case 'bullet':
      out.push(para(runsOf(b), { after: after ?? 2, numbering: { reference: 'bul', level: 0 } })); break;
    case 'role': {
      const r = [new TextRun({ text: b.title, font: FONT, size: SZ, bold: true })];
      if (b.dates) r.push(new TextRun({ text: ' | ' + b.dates, font: FONT, size: SZ }));
      const secondary = [b.org || b.employer || b.company, b.location, b.hours, b.series_grade]
        .filter(Boolean).join(', ');
      out.push(para(r, { before: 6, after: secondary ? 0 : (after ?? 2), keepNext: true }));
      if (secondary) out.push(para([new TextRun({ text: secondary, font: FONT, size: SZ })],
        { after: after ?? 2, keepNext: true }));
      break;
    }
    case 'spacer':
      out.push(para([new TextRun({ text: '', font: FONT, size: SZ })], { after: after ?? 6 })); break;
    default:
      console.error(`Unknown block type: ${b.type}`); process.exit(2);
  }
}

const doc = new Document({
  creator: spec.author || '', lastModifiedBy: spec.author || '', title: spec.title || '',
  styles: { default: { document: { run: { font: FONT, size: SZ } } } },
  numbering: { config: [{ reference: 'bul', levels: [{ level: 0, format: LevelFormat.BULLET, text: '•',
    alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 360, hanging: 240 } } } }] }] },
  sections: [{ properties: { page: { size: page, margin: { top: margin, right: margin, bottom: margin, left: margin } } }, children: out }],
});
Packer.toBuffer(doc).then(buf => {
  fs.writeFileSync(outPath, buf);
  console.log(`Wrote ${outPath} (${buf.length} bytes, ${out.length} paragraphs; docx ${docxVersion || 'version unknown'}).`);
});
