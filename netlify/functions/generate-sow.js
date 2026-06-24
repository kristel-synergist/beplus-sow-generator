/**
 * BePlus SOW Generator — Netlify Function
 * ----------------------------------------------------------
 * POST /.netlify/functions/generate-sow
 * Body: { clientName, clientSigName, clientSigTitle, role, notes,
 *         currency, headCount, effectiveDate, sowNumber, ... }
 *
 * 1. Calls Gemini 1.5 Flash to research the role and produce the
 *    service.description, resource.intro, taskCategories, requirements.
 * 2. Combines with the form's pricing + signature data.
 * 3. Builds a fully formatted .docx that mirrors the BePlus template.
 * 4. Returns the .docx as a binary download.
 *
 * Env var required: GEMINI_API_KEY  (get free at https://aistudio.google.com/apikey)
 */
const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  Header, Footer, AlignmentType, LevelFormat,
  TabStopType, TabStopPosition, HeadingLevel, BorderStyle,
  WidthType, ShadingType, PageNumber,
} = require("docx");

// ---------- rate card ----------
const RATES = {
  USD: { prefix: "USD ", monthly: 1500, setup: 350 },
  GBP: { prefix: "GBP ", monthly: 1200, setup: 280 },
  AUD: { prefix: "AUD ", monthly: 2300, setup: 540 },
};

// ---------- Gemini call ----------
async function researchRole({ role, clientName, notes }) {
  const apiKey = process.env.GEMINI_API_KEY;
  if (!apiKey) throw new Error("GEMINI_API_KEY env var not set");

  const sys = `You are writing a Statement of Work (SOW) for BePlus Outsourcing, deploying an offshore ${role} to the client "${clientName}". Produce the role research as a single JSON object that matches the schema below exactly. Use the optional notes to refine emphasis. Keep tone professional and advisor-grade.`;

  const userPrompt = `Role: ${role}
Client: ${clientName}
${notes ? `Additional notes to weave through the description: "${notes}"` : ""}

Return a JSON object with EXACTLY these fields (no extra fields, no markdown, no commentary):

{
  "serviceDescription": "1 concise paragraph (2-3 sentences) describing what BePlus delivers to ${clientName} via the deployed ${role}.",
  "resourceIntro": "1 paragraph (3-5 sentences) describing the ${role} role, framed as a force multiplier for ${clientName}. Mention how the role frees senior leadership to focus on growth.",
  "taskCategories": [
    {
      "title": "Category Name",
      "bullets": ["bullet 1", "bullet 2", "bullet 3", "bullet 4"]
    }
  ],
  "coreCompetencies": ["competency 1", "competency 2", "competency 3", "competency 4", "competency 5"],
  "experience": ["requirement 1 (with years)", "requirement 2", "requirement 3", "requirement 4"],
  "tools": ["tool category 1", "tool category 2", "tool category 3", "tool category 4", "tool category 5"]
}

Constraints:
- Provide 4-5 taskCategories, each with 4-6 specific bullets relevant to ${role}
- 4-5 coreCompetencies
- 3-4 experience requirements
- 4-5 tools/systems commonly used for this role
- Use em-dashes for emphasis, not hyphens, where natural
- Never use the words "synergy", "leverage" as a verb without object, or "robust"
${notes ? `- The notes "${notes}" should naturally appear across the description, not be tacked on` : ""}`;

  const url = `https://generativelanguage.googleapis.com/v1beta/models/gemini-1.5-flash:generateContent?key=${apiKey}`;
  const body = {
    contents: [{ parts: [{ text: sys + "\n\n" + userPrompt }] }],
    generationConfig: {
      responseMimeType: "application/json",
      temperature: 0.7,
      maxOutputTokens: 4096,
    },
  };

  const res = await fetch(url, {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify(body),
  });
  if (!res.ok) {
    const text = await res.text();
    throw new Error(`Gemini API error ${res.status}: ${text.slice(0, 400)}`);
  }
  const data = await res.json();
  const raw = data?.candidates?.[0]?.content?.parts?.[0]?.text;
  if (!raw) throw new Error("Gemini returned no content");

  let parsed;
  try { parsed = JSON.parse(raw); }
  catch (e) {
    // Strip code fences if Gemini accidentally added them
    const cleaned = raw.replace(/^```(?:json)?\n?/, "").replace(/```$/, "").trim();
    parsed = JSON.parse(cleaned);
  }
  return parsed;
}

// ---------- docx helpers ----------
const ARIAL = "Arial";
const BORDER_GRAY = { style: BorderStyle.SINGLE, size: 6, color: "CCCCCC" };
const ALL_BORDERS = { top: BORDER_GRAY, bottom: BORDER_GRAY, left: BORDER_GRAY, right: BORDER_GRAY };
const HEADER_FILL = "D9E2F3";

const fmtMoney = (n, prefix) => {
  const r = Math.round(n);
  return `${prefix}${r.toLocaleString("en-US")}`;
};
const numToWord = (n) => {
  const ones = ["zero","one","two","three","four","five","six","seven","eight","nine","ten","eleven","twelve"];
  return n >= 0 && n < ones.length ? ones[n] : String(n);
};

const P = (text, opts = {}) => new Paragraph({
  spacing: { after: 120, ...opts.spacing },
  alignment: opts.alignment,
  heading: opts.heading,
  children: [new TextRun({ text: text || "", bold: !!opts.bold, italics: !!opts.italics, font: ARIAL, size: opts.size || 22, color: opts.color })],
});
const Pmix = (runs, opts = {}) => new Paragraph({
  spacing: { after: 120, ...opts.spacing },
  children: runs.map(r => new TextRun({ ...r, font: r.font || ARIAL, size: r.size || 22 })),
});
const sectionHeading = (txt) => new Paragraph({
  spacing: { before: 280, after: 160 }, heading: HeadingLevel.HEADING_2,
  children: [new TextRun({ text: txt, bold: true, font: ARIAL, size: 26, color: "1F3864" })],
});
const subHeading = (txt) => new Paragraph({
  spacing: { before: 180, after: 100 },
  children: [new TextRun({ text: txt, bold: true, font: ARIAL, size: 22 })],
});
const bullet = (txt) => new Paragraph({
  numbering: { reference: "bullets", level: 0 },
  spacing: { after: 60 },
  children: [new TextRun({ text: txt, font: ARIAL, size: 22 })],
});
const numItem = (txt) => new Paragraph({
  numbering: { reference: "numbers", level: 0 },
  spacing: { after: 60 },
  children: [new TextRun({ text: txt, font: ARIAL, size: 22 })],
});

function infoTable(rows) {
  const cw = [3000, 6360];
  return new Table({
    width: { size: 9360, type: WidthType.DXA },
    columnWidths: cw,
    rows: rows.map(r => new TableRow({
      children: [
        new TableCell({ borders: ALL_BORDERS, width: { size: cw[0], type: WidthType.DXA },
          shading: { fill: HEADER_FILL, type: ShadingType.CLEAR },
          margins: { top: 80, bottom: 80, left: 140, right: 140 },
          children: [new Paragraph({ children: [new TextRun({ text: r[0], bold: true, font: ARIAL, size: 22 })] })] }),
        new TableCell({ borders: ALL_BORDERS, width: { size: cw[1], type: WidthType.DXA },
          margins: { top: 80, bottom: 80, left: 140, right: 140 },
          children: [new Paragraph({ children: [new TextRun({ text: r[1] || "", font: ARIAL, size: 22 })] })] }),
      ],
    })),
  });
}
function signatureTable(left, right) {
  const cw = [4500, 360, 4500];
  const cell = (lines) => new TableCell({
    borders: ALL_BORDERS, width: { size: cw[0], type: WidthType.DXA },
    margins: { top: 140, bottom: 140, left: 160, right: 160 },
    children: lines.map(l => new Paragraph({
      spacing: { after: 80 },
      children: [new TextRun({ text: l.text, bold: !!l.bold, font: ARIAL, size: 22 })],
    })),
  });
  const spacer = new TableCell({
    borders: { top: { style: BorderStyle.NONE }, bottom: { style: BorderStyle.NONE }, left: { style: BorderStyle.NONE }, right: { style: BorderStyle.NONE } },
    width: { size: cw[1], type: WidthType.DXA },
    children: [new Paragraph({ children: [new TextRun("")] })],
  });
  return new Table({
    width: { size: 9360, type: WidthType.DXA },
    columnWidths: cw,
    rows: [new TableRow({ children: [cell(left), spacer, cell(right)] })],
  });
}

// ---------- build doc ----------
function buildDoc(d) {
  const rate = RATES[d.currency] || RATES.USD;
  const monthly = Number(d.monthlyOverride || rate.monthly);
  const setup = Number(d.setupOverride || rate.setup);
  const heads = Number(d.headCount || 1);
  const weekly = monthly / 4;
  const prepay = weekly * 2 * heads;
  const totalSetup = setup * heads;
  const totalInitial = totalSetup + prepay;
  const buyout = monthly * 12 * heads;
  const prefix = rate.prefix;
  const provider = "BePlus Outsourcing";
  const client = d.clientName;
  const ai = d.ai; // researched fields

  const children = [];

  // Title
  children.push(new Paragraph({
    spacing: { after: 240 }, alignment: AlignmentType.CENTER,
    children: [new TextRun({ text: "STATEMENT OF WORK (SOW)", bold: true, font: ARIAL, size: 32, color: "1F3864" })],
  }));

  children.push(infoTable([
    ["Project Title", `Offshore Operational Support Services — ${d.role}`],
    ["Client", client],
    ["Provider", provider],
    ["Effective Date", d.effectiveDate],
    ["SOW Number", d.sowNumber],
    ["Governing Document", d.governingDocument || "Service Agreement dated April 7, 2026"],
  ]));
  children.push(P("", { spacing: { after: 200 } }));

  // 1. Purpose
  children.push(sectionHeading("1. Purpose"));
  children.push(P(`This Statement of Work defines service scope, roles, commercial terms, onboarding requirements, governance, and delivery expectations for offshore operational support services provided by ${provider} to ${client}.`));

  // 2. Service Description
  children.push(sectionHeading("2. Service Description"));
  children.push(P(ai.serviceDescription));

  // 3. Resource Allocation
  children.push(sectionHeading("3. Resource Allocation"));
  const word = numToWord(heads).charAt(0).toUpperCase() + numToWord(heads).slice(1);
  children.push(P(`${word} (${heads}) full-time personnel:`));
  for (let i = 0; i < heads; i++) children.push(bullet(`One (1) ${d.role}`));

  // 4. Role Definition
  children.push(sectionHeading("4. Role Definition"));
  children.push(subHeading(d.role));
  children.push(P(ai.resourceIntro));

  (ai.taskCategories || []).forEach(cat => {
    children.push(subHeading(cat.title));
    children.push(P("Responsibilities include:"));
    (cat.bullets || []).forEach(b => children.push(bullet(b)));
  });

  children.push(subHeading("Requirements"));
  if (ai.coreCompetencies?.length) {
    children.push(Pmix([{ text: "Core Competencies:", bold: true }]));
    ai.coreCompetencies.forEach(b => children.push(bullet(b)));
  }
  if (ai.experience?.length) {
    children.push(Pmix([{ text: "Experience:", bold: true }]));
    ai.experience.forEach(b => children.push(bullet(b)));
  }
  if (ai.tools?.length) {
    children.push(Pmix([{ text: "Tools & Systems (Preferred):", bold: true }]));
    ai.tools.forEach(b => children.push(bullet(b)));
  }

  // 5. Responsibilities
  children.push(sectionHeading("5. Responsibilities of the Parties"));
  children.push(subHeading(`${provider} Responsibilities`));
  ["Employment, HR, and supervision of personnel","Infrastructure provisioning and workstation setup","Attendance, coverage, and productivity oversight","Reporting and governance","Data handling and access management","Training and knowledge retention support","Issue and escalation management"].forEach(b => children.push(bullet(b)));
  children.push(subHeading(`${client} Responsibilities`));
  ["Knowledge transfer and workflow training","System and credential provisioning","Operational priorities and acceptance criteria","SOPs, policies, compliance requirements, and business logic","Feedback, clarifications, and performance evaluations"].forEach(b => children.push(bullet(b)));

  // 6-8
  children.push(sectionHeading("6. Go-Live Requirements"));
  children.push(P("Go-live shall not commence until the following prerequisites are completed:"));
  ["Total Initial Payment received","Implementation Meeting completed","System access provisioned","Workflow/SOP handover completed","Tooling requirements confirmed","Training materials provided (if applicable)"].forEach(b => children.push(bullet(b)));

  children.push(sectionHeading("7. Onboarding Timeline"));
  ["Week 0: Implementation & Access Provisioning","Week 1–2: Training & Shadow","Week 3–4: Operational Ramp","Week 5+: Stabilization & Baseline Performance"].forEach(b => children.push(bullet(b)));

  children.push(sectionHeading("8. Governance, Reporting & Escalations"));
  children.push(subHeading("Reporting Deliverables"));
  ["Weekly operational report","Monthly performance summary","Optional Quarterly Business Review for scale scenarios"].forEach(b => children.push(bullet(b)));
  children.push(subHeading("Escalation Path"));
  ["Project Manager","Operations Lead",`Operating Partner, ${provider}`].forEach(b => children.push(numItem(b)));

  // 9. Commercial Terms
  children.push(sectionHeading("9. Commercial Terms"));
  children.push(subHeading("Seat Rates"));
  children.push(bullet(`Total Seats: ${heads}`));
  children.push(bullet(`Rate: ${fmtMoney(monthly, prefix)} per seat per month (fixed)`));
  children.push(subHeading("Setup Fees (One-Time)"));
  children.push(bullet(`${fmtMoney(setup, prefix)} per seat`));
  children.push(bullet(`Total Setup Fee: ${fmtMoney(totalSetup, prefix)}`));
  children.push(subHeading("Two-Week Prepayment"));
  children.push(bullet(`Weekly Rate per Seat: ${fmtMoney(monthly, prefix)} ÷ 4 = ${fmtMoney(weekly, prefix)}`));
  children.push(bullet(`Weekly Rate for ${heads} Seat${heads>1?"s":""}: ${fmtMoney(weekly * heads, prefix)}`));
  children.push(bullet(`Two-Week Prepay Total: ${fmtMoney(prepay, prefix)}`));
  children.push(subHeading("Total Initial Payment Due Prior to Onboarding"));
  children.push(bullet(`Setup Fees: ${fmtMoney(totalSetup, prefix)}`));
  children.push(bullet(`Two-Week Prepay: ${fmtMoney(prepay, prefix)}`));
  children.push(Pmix([{ text: `Total Initial Amount Due: ${fmtMoney(totalInitial, prefix)}`, bold: true }], { spacing: { before: 100, after: 120 } }));
  children.push(P("This total must be received before implementation scheduling, access provisioning, or seat deployment.", { italics: true }));
  children.push(subHeading("Billing Cycle"));
  children.push(P("Billing will continue bi-weekly. After three (3) months, the Parties may mutually agree to stay within Net 15 terms."));
  children.push(subHeading("Annual Rate Adjustment"));
  children.push(P("A seven percent (7%) annual rate increase shall apply at renewal."));

  // 10-15
  children.push(sectionHeading("10. Lock-In & Termination"));
  children.push(subHeading("Lock-In Term"));
  children.push(P(`3 months as an initial trial period. ${client} may request a personnel change after the first 28-day speed-to-proficiency sprint depending on KPI delivery.`));
  children.push(subHeading("Termination for Convenience"));
  children.push(P(`If ${client} terminates for convenience within the 3-month Lock-In Term, it shall pay the remaining value of the unelapsed term.`));
  children.push(subHeading("Termination for Cause"));
  children.push(P("Termination for cause is permitted for material breach if not cured within thirty (30) days of written notice."));
  children.push(subHeading("Non-Payment"));
  children.push(P("Services may be paused for non-payment exceeding ten (10) days."));

  children.push(sectionHeading("11. Change Orders"));
  children.push(P("Any change materially altering workload, scope, seat count, compliance standards, or tooling shall require a written change order with corresponding commercial adjustments."));

  children.push(sectionHeading("12. Non-Solicitation & Buyout"));
  children.push(P(`${client} shall not solicit, hire, or contract ${provider} personnel directly during the term and for twenty-four (24) months thereafter. If ${client} elects to hire a ${provider} resource directly, a buyout fee equal to twelve (12) months of seat fees (${fmtMoney(buyout, prefix)}) shall apply.`));

  children.push(sectionHeading("13. Tools, IP & Work Product"));
  children.push(subHeading("Tools & Infrastructure"));
  children.push(P(`Tools and infrastructure provided by ${provider} remain as ${provider} property unless separately licensed or purchased.`));
  children.push(subHeading("Work Product Ownership"));
  children.push(P(`All outputs produced for ${client} under this SOW are deemed client-owned upon full payment.`));
  children.push(subHeading("Data Security & Compliance"));
  children.push(P(`${provider} shall maintain operational data handling procedures. Data shall be returned or destroyed at end of term upon written request.`));

  children.push(sectionHeading("14. Seat Expansion"));
  children.push(P("Additional seats may be added through written amendment without renegotiating this SOW."));
  children.push(sectionHeading("15. Acceptance Criteria"));
  children.push(P("Services will be deemed accepted upon stabilization and continuation beyond onboarding without written objection."));

  // 16. Signatures
  children.push(sectionHeading("16. Signatures"));
  children.push(P("By signing below, both parties agree to be bound by the terms of this Statement of Work."));
  children.push(P(""));
  children.push(signatureTable(
    [
      { text: "For and on behalf of:", bold: true },
      { text: client },
      { text: "" },
      { text: "Signature: ___________________________" },
      { text: `Name: ${d.clientSigName || ""}` },
      { text: `Title: ${d.clientSigTitle || ""}` },
      { text: "Date: ___________________________" },
    ],
    [
      { text: "For and on behalf of:", bold: true },
      { text: provider },
      { text: "" },
      { text: "Signature: ___________________________" },
      { text: `Name: ${d.provSigName || "Paul Emmanuel Torres"}` },
      { text: `Title: ${d.provSigTitle || "Head of Operations"}` },
      { text: "Date: ___________________________" },
    ]
  ));
  children.push(P(""));
  children.push(P("Signature: _____________________________"));
  children.push(P(`Name: ${d.witSigName || "Kristel Coleongco, CLSSBB"}`));
  children.push(P(`Title: ${d.witSigTitle || "Head of Growth and Revenue"}`));
  children.push(P("Date: _____________________________"));

  return new Document({
    creator: provider,
    title: `${provider} SOW – ${client}`,
    styles: {
      default: { document: { run: { font: ARIAL, size: 22 } } },
      paragraphStyles: [
        { id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true,
          run: { size: 26, bold: true, font: ARIAL, color: "1F3864" },
          paragraph: { spacing: { before: 240, after: 140 }, outlineLevel: 1 } },
      ],
    },
    numbering: {
      config: [
        { reference: "bullets",
          levels: [{ level: 0, format: LevelFormat.BULLET, text: "•", alignment: AlignmentType.LEFT,
            style: { paragraph: { indent: { left: 720, hanging: 360 } } } }] },
        { reference: "numbers",
          levels: [{ level: 0, format: LevelFormat.DECIMAL, text: "%1.", alignment: AlignmentType.LEFT,
            style: { paragraph: { indent: { left: 720, hanging: 360 } } } }] },
      ],
    },
    sections: [{
      properties: { page: { size: { width: 12240, height: 15840 }, margin: { top: 1440, right: 1440, bottom: 1440, left: 1440 } } },
      headers: { default: new Header({ children: [new Paragraph({ alignment: AlignmentType.RIGHT,
        children: [new TextRun({ text: `${provider} – Statement of Work`, font: ARIAL, size: 18, color: "808080" })] })] }) },
      footers: { default: new Footer({ children: [new Paragraph({ alignment: AlignmentType.CENTER,
        tabStops: [{ type: TabStopType.RIGHT, position: TabStopPosition.MAX }],
        children: [
          new TextRun({ text: `${provider} | Confidential`, font: ARIAL, size: 18, color: "808080" }),
          new TextRun({ text: "\t", font: ARIAL, size: 18 }),
          new TextRun({ text: "Page ", font: ARIAL, size: 18, color: "808080" }),
          new TextRun({ children: [PageNumber.CURRENT], font: ARIAL, size: 18, color: "808080" }),
        ] })] }) },
      children,
    }],
  });
}

// ---------- handler ----------
exports.handler = async (event) => {
  if (event.httpMethod !== "POST") {
    return { statusCode: 405, body: "Method Not Allowed" };
  }
  try {
    const body = JSON.parse(event.body || "{}");
    // Validate
    const required = ["clientName","clientSigName","clientSigTitle","role","currency"];
    for (const k of required) {
      if (!body[k]) return { statusCode: 400, body: JSON.stringify({ error: `Missing field: ${k}` }) };
    }

    // 1) AI role research
    const ai = await researchRole({ role: body.role, clientName: body.clientName, notes: body.notes });

    // 2) Build doc
    const doc = buildDoc({ ...body, ai });
    const buffer = await Packer.toBuffer(doc);

    // 3) Return as base64
    const slug = (body.clientName || "Client").replace(/[^A-Za-z0-9]+/g, "");
    const dateTag = (body.effectiveDate || new Date().toISOString().slice(0,10)).replace(/-/g, "");
    const filename = `SOW_BePlus_${slug}_${dateTag}.docx`;

    return {
      statusCode: 200,
      headers: {
        "Content-Type": "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        "Content-Disposition": `attachment; filename="${filename}"`,
        "Cache-Control": "no-store",
      },
      body: buffer.toString("base64"),
      isBase64Encoded: true,
    };
  } catch (err) {
    console.error("generate-sow error:", err);
    return {
      statusCode: 500,
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ error: err.message || "Generation failed" }),
    };
  }
};
