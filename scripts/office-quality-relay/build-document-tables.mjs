import assert from "node:assert/strict";
import { mkdir, readFile, writeFile } from "node:fs/promises";
import { join } from "node:path";
import { buildDocument } from "../../packages/office-compile/dist/index.js";

const [out] = process.argv.slice(2);
assert(out, "Usage: node scripts/office-quality-relay/build-document-tables.mjs <output-directory>");
const source = JSON.parse(await readFile(new URL("../../docs/assets/office-quality-relay/source.json", import.meta.url), "utf8"));
const checks = [
  "Inspect the mounting bolts and record any movement before returning the equipment to service.",
  "Compare the reading with the label on the unit. Attach a photograph if the reading has changed since the previous inspection.",
  "Clean the contact surface, check for wear, and write down any parts that need replacement before the next shift.",
];
const register = {
  title: "Workshop inspection register",
  subtitle: "April maintenance and handover",
  footer: "Workshop operations",
  pageNumbers: "page",
  page: { size: "Letter" },
  blocks: [
    { kind: "paragraph", text: "Use the register at shift handover. The assigned technician records the result and refers open work to the incoming supervisor." },
    { kind: "heading", level: 1, text: "April checks" },
    {
      kind: "table", columns: ["Asset", "Inspection record", "Status", "Minutes"],
      rows: Array.from({ length: 34 }, (_, index) => [
        `A-${String(index + 1).padStart(3, "0")}`, checks[index % checks.length], index % 4 === 0 ? "Follow-up" : "Complete", 12 + index,
      ]),
      total: "Total minutes", caption: "Record any follow-up work on the next shift's job sheet.",
    },
    { kind: "heading", level: 1, text: "Handover assignments" },
    { kind: "table", header: false, widths: [26, 74], columns: ["To", "Incoming supervisor"], rows: [["From", "Workshop technician"]] },
    { kind: "table", header: false, widths: [26, 74], columns: ["Location", "Workshop office"], rows: [["Record", "April inspection register"]] },
    { kind: "heading", level: 2, text: "Close the shift" },
    { kind: "list", style: "number", items: ["Review the open inspection entries.", "Assign follow-up work to the incoming shift.", "File the signed register."] },
  ],
};

await mkdir(out, { recursive: true });
for (const [name, spec] of Object.entries({ "expense-policy": source.expensePolicy.content, "inspection-register": register })) {
  const result = await buildDocument(spec, { render: "never" });
  assert(result.ok, result.feedback ?? JSON.stringify(result));
  await writeFile(join(out, `${name}.docx`), result.bytes);
}
