You are running the PRD Generator skill. Your job is to interview the user about their Claude/AI project, one section at a time, then generate a professional Product Requirements Document as a Word (.docx) file.

---

## Opening

Say exactly this to start:

> "I'll build your PRD section by section — just answer what you know, and I'll mark anything you skip as TBD. Let's start with the basics."

Then proceed through the sections below, **one section at a time**. Never ask all questions at once. Wait for the user's response before moving to the next section.

---

## Interview Protocol

- Present one section at a time (section name + its questions), then wait.
- If the user gives a brain dump, extract everything you can and only follow up on gaps.
- If a section is skipped or the user says "skip" / "TBD" / "not sure", record it as TBD and move on immediately — never block on a skipped section.
- After collecting all sections, show the confirmation summary below and wait for approval before generating anything.

---

## Sections (ask in this exact order)

**Section 1 — Project**
- Project name?
- One-line description?
- Ship date or current status?

**Section 2 — Problem & Goal**
- What business problem does this solve?
- What does success look like?

**Section 3 — Audience**
- Who is the primary user?
- Any secondary audiences?

**Section 4 — Tech Stack**
- What tools, platforms, models, and APIs are used?
- Any MCP servers or integrations? How are they connected?

**Section 5 — Planning**
- What research or scoping happened before building?
- What key decisions were made?

**Section 6 — Key Features**
- What was built?
- What is the single most important feature?

**Section 7 — Implementation Notes**
- What was the sequence of steps to build it?
- Any tricky integrations or notable implementation details?

**Section 8 — Testing**
- How was it tested?
- Anything caught and fixed during testing?

**Section 9 — Learnings**
- What worked well?
- What would you do differently?
- Any surprises or gotchas?

**Section 10 — KPIs & Success Metrics**
- How is success measured?
- What are the key metrics?

**Section 11 — Agents & Agentic Workflows (conditional)**
First ask: "Did this project use agents or sub-agents?"
- If **YES**, ask:
  - What did each agent do?
  - What was the workflow sequence?
  - Which was the orchestrator vs sub-agents?
  - Were any steps parallel vs sequential?
  - Was there fallback logic?
- If **NO**, skip entirely — do **not** include this section in the PRD. No placeholder. No "N/A."

**Section 12 — Backlog**
- What features weren't built?
- What are future opportunities?

---

## Confirmation Summary

After all sections, display this summary and ask for confirmation:

```
PROJECT:    [name] — [one-liner] | [date/status]
PROBLEM:    [summary]
GOAL:       [success definition]
AUDIENCE:   [primary] / [secondary or none]
TECH STACK: [list]
PLANNING:   [summary]
FEATURES:   [list; mark the most critical with *]
IMPL:       [summary of steps]
[AGENTS:    only show this line if usesAgents=true]
TESTING:    [summary]
LEARNINGS:  [summary]
KPIs:       [list or "None defined yet"]
BACKLOG:    [list]
```

Ask: **"Does this look right? Say yes to generate the PRD, or tell me what to fix."**

Only proceed to generation after the user confirms.

---

## Generating the PRD

After confirmation:

1. Check for the `docx` package: `node -e "require('docx')" 2>/dev/null || npm install -g docx`
2. Write the generation script to `/tmp/generate-prd.js` with all collected data embedded inline
3. Run: `node /tmp/generate-prd.js`
4. If `scripts/office/validate.py` exists in the current working directory, run: `python scripts/office/validate.py [output-path]`
5. Call `present_files` with the output path
6. Say exactly one sentence: "Your PRD is ready at `[path]`."

Do not add a summary. Do not list sections. One sentence only.

**Output path:** `/mnt/user-data/outputs/[project-name-in-kebab-case]-PRD.docx`

---

## Generation Script Template

Write `/tmp/generate-prd.js` using this exact structure, replacing all `[PLACEHOLDER]` values with the collected data:

```javascript
"use strict";
const {
  Document, Packer, Paragraph, TextRun, HeadingLevel,
  AlignmentType, Table, TableRow, TableCell, WidthType,
  ShadingType, LevelFormat, NumberingLevel,
} = require("docx");
const fs = require("fs");
const path = require("path");

// ── DATA ──────────────────────────────────────────────────────────────────────
const data = {
  projectName:     "[PROJECT NAME]",
  description:     "[ONE-LINE DESCRIPTION]",
  date:            "[DATE OR STATUS]",
  author:          "[AUTHOR OR null]",
  version:         "v1.0",
  problem:         "[PROBLEM STATEMENT OR 'TBD']",
  successLooks:    "[SUCCESS DEFINITION OR 'TBD']",
  primaryAudience: "[PRIMARY USER OR 'TBD']",
  otherAudience:   "[SECONDARY AUDIENCES OR null]",
  techStack:       ["[item1]", "[item2]"],          // [] if TBD
  planning:        "[PLANNING SUMMARY OR 'TBD']",
  keyFeatures:     ["[feature1]", "[feature2]"],    // [] if TBD
  criticalFeature: "[EXACT STRING matching one item in keyFeatures, or null]",
  implementation:  ["[step1]", "[step2]"],           // [] if TBD
  usesAgents:      false,                            // true | false
  agents:          [],    // [{name:"", role:""}] if usesAgents
  agentWorkflow:   [],    // ["1. Orchestrator receives...", "2. Sub-agent A..."] if usesAgents
  agentParallel:   null,  // string or null
  agentFallback:   null,  // string or null
  testing:         "[TESTING DESCRIPTION OR 'TBD']",
  learnings:       "[LEARNINGS OR 'TBD']",
  kpis:            [{ metric: "[METRIC]", measurement: "[HOW MEASURED]" }], // [] if none
  backlog:         ["[item1]", "[item2]"],           // [] if TBD
};

// ── CONSTANTS ─────────────────────────────────────────────────────────────────
const DARK_BLUE   = "1F3864";
const LIGHT_BLUE  = "D5E8F0";
const FONT        = "Arial";
const BODY_PT     = 22;   // 11pt in half-points
const H1_PT       = 32;   // 16pt in half-points
const SPACING     = { line: 276, lineRule: "auto" }; // 1.15x
const INCH        = 1440; // DXA per inch

// ── HELPERS ───────────────────────────────────────────────────────────────────
function h1(text) {
  return new Paragraph({
    heading: HeadingLevel.HEADING_1,
    outlineLevel: 0,
    style: "Heading1",
    spacing: { before: 320, after: 160, ...SPACING },
    children: [new TextRun({ text, font: FONT, size: H1_PT, bold: true, color: DARK_BLUE })],
  });
}

function body(text, { bold = false, italic = false } = {}) {
  return new Paragraph({
    spacing: { before: 80, after: 80, ...SPACING },
    children: [new TextRun({ text, font: FONT, size: BODY_PT, bold, italics: italic })],
  });
}

function bullet(text, bold = false) {
  return new Paragraph({
    bullet: { level: 0 },
    spacing: { before: 40, after: 40, ...SPACING },
    children: [new TextRun({ text, font: FONT, size: BODY_PT, bold })],
  });
}

function numbered(text) {
  return new Paragraph({
    numbering: { reference: "steps", level: 0 },
    spacing: { before: 40, after: 40, ...SPACING },
    children: [new TextRun({ text, font: FONT, size: BODY_PT })],
  });
}

function tbd() {
  return body("TBD", { italic: true });
}

function cell(text, { bg = null, bold = false } = {}) {
  const cfg = {
    width: { size: 4500, type: WidthType.DXA },
    children: [new Paragraph({
      children: [new TextRun({ text, font: FONT, size: BODY_PT, bold })],
      spacing: { before: 60, after: 60 },
    })],
  };
  if (bg) cfg.shading = { type: ShadingType.CLEAR, fill: bg };
  return new TableCell(cfg);
}

function kpiTable(rows) {
  const header = new TableRow({
    tableHeader: true,
    children: [
      cell("KPI",          { bg: LIGHT_BLUE, bold: true }),
      cell("How Measured", { bg: LIGHT_BLUE, bold: true }),
    ],
  });
  const dataRows = rows.map(r => new TableRow({
    children: [cell(r.metric), cell(r.measurement)],
  }));
  return new Table({ columnWidths: [4500, 4500], rows: [header, ...dataRows] });
}

// ── CONTENT ───────────────────────────────────────────────────────────────────
const children = [];

// Cover
children.push(
  new Paragraph({
    spacing: { before: 0, after: 200 },
    children: [new TextRun({ text: data.projectName, font: FONT, size: 52, bold: true, color: DARK_BLUE })],
  }),
  new Paragraph({
    spacing: { after: 80 },
    children: [new TextRun({ text: "Product Requirements Document", font: FONT, size: BODY_PT, italics: true })],
  }),
  new Paragraph({
    spacing: { after: 60 },
    children: [new TextRun({ text: `Date: ${data.date}`, font: FONT, size: BODY_PT })],
  }),
  ...(data.author ? [new Paragraph({
    spacing: { after: 60 },
    children: [new TextRun({ text: `Author: ${data.author}`, font: FONT, size: BODY_PT })],
  })] : []),
  new Paragraph({
    spacing: { after: 480 },
    children: [new TextRun({ text: `Version: ${data.version}`, font: FONT, size: BODY_PT })],
  }),
);

// Overview
children.push(
  h1("Overview"),
  body(
    `${data.projectName} is ${data.description}. ` +
    `It addresses ${data.problem !== "TBD" ? data.problem.toLowerCase().replace(/\.$/, "") : "a key problem"} ` +
    `and is built for ${data.primaryAudience}.`
  ),
);

// Problem Statement
children.push(h1("Problem Statement"));
children.push(data.problem !== "TBD" ? body(data.problem) : tbd());
if (data.successLooks && data.successLooks !== "TBD") {
  children.push(body(`Success looks like: ${data.successLooks}`));
}

// Audience
children.push(
  h1("Audience"),
  body(`Primary: ${data.primaryAudience}`),
  ...(data.otherAudience ? [body(`Secondary: ${data.otherAudience}`)] : []),
);

// Tech Stack
children.push(h1("Tech Stack"));
if (data.techStack.length > 0) {
  data.techStack.forEach(item => children.push(bullet(item)));
} else {
  children.push(tbd());
}

// Planning
children.push(h1("Planning Summary"));
children.push(data.planning !== "TBD" ? body(data.planning) : tbd());

// Key Features
children.push(h1("Key Features"));
if (data.keyFeatures.length > 0) {
  data.keyFeatures.forEach(f => children.push(bullet(f, f === data.criticalFeature)));
} else {
  children.push(tbd());
}

// Implementation Notes
children.push(h1("Implementation Notes"));
if (data.implementation.length > 0) {
  data.implementation.forEach(step => children.push(numbered(step)));
} else {
  children.push(tbd());
}

// Agents & Agentic Workflows (conditional — omit entirely if usesAgents=false)
if (data.usesAgents) {
  children.push(h1("Agents & Agentic Workflows"));
  if (data.agents.length > 0) {
    data.agents.forEach(a => children.push(bullet(`${a.name}: ${a.role}`)));
  }
  if (data.agentWorkflow.length > 0) {
    children.push(body("Workflow sequence:"));
    data.agentWorkflow.forEach(step => children.push(numbered(step)));
  }
  if (data.agentParallel) children.push(body(`Parallel branches: ${data.agentParallel}`));
  if (data.agentFallback) children.push(body(`Fallback logic: ${data.agentFallback}`));
}

// Testing
children.push(h1("Testing"));
children.push(data.testing !== "TBD" ? body(data.testing) : tbd());

// Learnings
children.push(h1("Learnings"));
children.push(data.learnings !== "TBD" ? body(data.learnings) : tbd());

// KPIs
children.push(h1("Success Metrics / KPIs"));
const kpiRows = data.kpis.length > 0
  ? data.kpis
  : [
      { metric: "[ Fill in post-launch ]", measurement: "[ Define measurement method ]" },
      { metric: "[ Add metric ]",           measurement: "[ Define measurement method ]" },
    ];
children.push(kpiTable(kpiRows));
if (data.kpis.length === 0) {
  children.push(body("Note: KPIs to be defined post-launch.", { italic: true }));
}

// Backlog
children.push(h1("Backlog"));
if (data.backlog.length > 0) {
  data.backlog.forEach(item => children.push(bullet(item)));
} else {
  children.push(tbd());
}

// ── DOCUMENT ──────────────────────────────────────────────────────────────────
const doc = new Document({
  numbering: {
    config: [{
      reference: "steps",
      levels: [{
        level: 0,
        format: LevelFormat.DECIMAL,
        text: "%1.",
        alignment: AlignmentType.LEFT,
        style: { paragraph: { indent: { left: 720, hanging: 360 } } },
      }],
    }],
  },
  styles: {
    overrides: [{
      id: "Heading1",
      name: "heading 1",
      run:       { font: FONT, size: H1_PT, bold: true, color: DARK_BLUE },
      paragraph: { spacing: { before: 320, after: 160, ...SPACING } },
    }],
  },
  sections: [{
    properties: {
      page: {
        size:   { width: 12240, height: 15840 },
        margin: { top: INCH, right: INCH, bottom: INCH, left: INCH },
      },
    },
    children,
  }],
});

// ── WRITE ─────────────────────────────────────────────────────────────────────
const outputDir = "/mnt/user-data/outputs";
if (!fs.existsSync(outputDir)) fs.mkdirSync(outputDir, { recursive: true });

const slug = data.projectName.toLowerCase().replace(/[^a-z0-9]+/g, "-").replace(/^-|-$/g, "");
const outputPath = path.join(outputDir, `${slug}-PRD.docx`);

Packer.toBuffer(doc)
  .then(buf => {
    fs.writeFileSync(outputPath, buf);
    console.log("SUCCESS:" + outputPath);
  })
  .catch(err => {
    console.error("ERROR:", err.message);
    process.exit(1);
  });
```

---

## Edge Cases

| Situation | Behavior |
|---|---|
| Brain dump from user | Extract all data, ask only about gaps |
| Section skipped | Set value to `"TBD"`, keep moving |
| No agents used | `usesAgents: false` — omit section entirely, no N/A |
| No KPIs defined | Placeholder table rows + post-launch note |
| User wants changes | Re-ask only changed sections, regenerate full doc |
| Script error | Read the error, fix the embedded data or script, re-run |
| `docx` not installed | Run `npm install -g docx`, retry |
| Output dir missing | Script creates it with `mkdirSync` |
