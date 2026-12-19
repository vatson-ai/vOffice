import type { Brief } from "./briefs.ts";

export type SeededBrief = Brief &
  ({ expectedFailure: RegExp } | ({ visualReview: string } & ({ expectedPages?: never } | { expectedPages: number; expectedSparsePage: number })));

export const SEEDED: SeededBrief[] = [
  {
    id: "seeded-formula-error",
    format: "workbook",
    brief: "A division by an empty cell: a formula error.",
    expectedFailure: /^\d+ formula errors$/,
    expectCharts: 0,
    spec: {
      sheets: [
        {
          name: "Margin",
          cells: [
            { ref: "A1", value: "Revenue", role: "label" },
            { ref: "B1", value: 1000, role: "input" },
            { ref: "A2", value: "Units", role: "label" },
            { ref: "A3", value: "Revenue per unit", role: "label" },
            { ref: "B3", formula: "=B1/B2", role: "calc" },
          ],
        },
      ],
    },
  },
  {
    id: "seeded-clipped-label",
    format: "workbook",
    brief: "A long label in a merge of two narrow columns next to a filled cell: clipped text.",
    expectedFailure: /^clipped:/,
    expectCharts: 0,
    spec: {
      sheets: [
        {
          name: "Inputs",
          // A lone label in a narrow column is now widened or wrapped by the compiler; a merge is not.
          merges: ["A1:B1"],
          columns: [
            { col: "A", width: 8 },
            { col: "B", width: 8 },
          ],
          cells: [
            { ref: "A1", value: "Average monthly subscription revenue per customer", role: "label" },
            { ref: "C1", value: 49, role: "input" },
          ],
        },
      ],
    },
  },
  {
    id: "seeded-broken-word",
    format: "deck",
    brief: "A word too long for its column: broken across lines.",
    expectedFailure: /^broken words:/,
    expectCharts: 0,
    spec: {
      title: "Seeded defect",
      slides: [
        {
          kind: "twoColumn",
          title: "Two columns",
          left: { heading: "Left", bullets: ["Internationalisationsbeauftragtenstellvertretung"] },
          right: { heading: "Right", bullets: ["Short"] },
        },
      ],
    },
  },
  {
    id: "seeded-missing-chart",
    format: "deck",
    brief: "The brief asks for a chart and the deck has none.",
    expectedFailure: /^0\/1 native charts$/,
    expectCharts: 1,
    spec: { title: "Seeded defect", slides: [{ kind: "bullets", title: "Revenue by quarter", bullets: ["Q1 1.1", "Q2 1.3"] }] },
  },
  {
    id: "seeded-typed-numbers",
    format: "document",
    brief: "A numbered list typed as paragraphs: no Word numbering.",
    expectedFailure: /paragraphs start with a typed list marker$/,
    expectCharts: 0,
    spec: {
      title: "Seeded defect",
      blocks: [
        { kind: "heading", level: 1, text: "Rules" },
        { kind: "paragraph", text: "1. Submit claims within 30 days." },
        { kind: "paragraph", text: "2. Attach a receipt." },
      ],
    },
  },
  {
    id: "seeded-tiny-type",
    format: "workbook",
    brief: "A handover checklist with one approval instruction set in tiny type.",
    visualReview: "On page 1, the approval instruction is set at 6 pt. Verify its readability alongside the two standard-size rows.",
    expectCharts: 0,
    spec: {
      sheets: [
        {
          name: "Handover",
          columns: [{ col: "A", width: 46 }],
          cells: [
            { ref: "A1", value: "Month-end handover", role: "header" },
            { ref: "A2", value: "Reconcile the cash accounts.", role: "label" },
            { ref: "A3", value: "Obtain finance approval before closing.", role: "label", style: { fontSize: 6 } },
            { ref: "A4", value: "Archive the signed reconciliation.", role: "label" },
          ],
        },
      ],
    },
  },
  {
    id: "seeded-whitespace",
    format: "document",
    brief: "A short claim procedure with unnecessary page breaks around a single instruction.",
    visualReview: "Page 2 separates an approval instruction from the surrounding steps and leaves most of the page unused. The sparse-page signal identifies low text coverage. Judge whether the break serves a purpose.",
    expectedPages: 3,
    expectedSparsePage: 2,
    expectCharts: 0,
    spec: {
      title: "Claims procedure",
      blocks: [
        { kind: "heading", level: 1, text: "Submission" },
        { kind: "paragraph", text: "Submit the expense within 30 days of purchase. Attach the receipt and explain the business purpose." },
        { kind: "pageBreak" },
        { kind: "paragraph", text: "Wait for written approval." },
        { kind: "pageBreak" },
        { kind: "heading", level: 1, text: "Reimbursement" },
        { kind: "paragraph", text: "Finance pays approved claims in the next payroll cycle and keeps the receipt with the payment record." },
      ],
    },
  },
  {
    id: "seeded-alignment",
    format: "document",
    brief: "A short procedure with one body paragraph misplaced against the right margin.",
    visualReview: "On page 1, the second instruction sits against the right margin. Check whether it shares the alignment of the surrounding instructions.",
    expectCharts: 0,
    spec: {
      title: "Supplier setup",
      blocks: [
        { kind: "heading", level: 1, text: "Verification" },
        { kind: "paragraph", text: "Confirm the supplier's registered name." },
        { kind: "paragraph", text: "Verify bank details by phone.", align: "right" },
        { kind: "paragraph", text: "Record the reviewer and approval date." },
      ],
    },
  },
];
