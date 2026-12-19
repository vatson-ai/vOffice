import assert from "node:assert/strict";
import { mkdir, readFile, writeFile } from "node:fs/promises";
import { join } from "node:path";
import { buildDocument } from "../../packages/office-compile/dist/index.js";

const [out] = process.argv.slice(2);
assert(out, "Usage: node scripts/office-quality-relay/build-document-design.mjs <output-directory>");
const source = JSON.parse(await readFile(new URL("../../docs/assets/office-quality-relay/source.json", import.meta.url), "utf8"));
const policy = source.expensePolicy.content;

const workflow = [
  [
    "Intake",
    "Record the time, location, and equipment identifier when a request arrives. Describe the symptoms in the requester's words. Use the same identifier on later records so a reviewer can trace decisions from intake through handover.",
    "Ask whether the equipment is still in use, what work depends on it, and whether a replacement is available. If an answer is unknown, record who will confirm it and when the team needs the answer.",
    "Assign an owner before moving the request to inspection. The owner checks that the request identifies the asset and gives the next shift a reliable point of contact.",
  ],
  [
    "Inspection",
    "Start with the symptoms recorded at intake and check which ones can still be reproduced. Record the observed behavior and the conditions under which it occurs. Attach the relevant observations to the request.",
    "Compare your observations with the service history before suggesting a repair. Note any recent work that could affect the diagnosis and record the reason for ordering additional checks.",
    "If the cause remains uncertain, leave the diagnosis open and assign the next check to a named person. Tell the owner what evidence would support a decision.",
  ],
  [
    "Planning",
    "Describe the proposed work, the parts it requires, and when they will arrive. Confirm whether the work can be done without blocking another job or taking a shared tool out of service.",
    "Plan handoffs with the affected shifts. Give each shift the slot, the assigned person, and the work that must be complete before the next team can start.",
    "Record the planned completion time and identify any approval needed before work starts. The request owner updates the plan when parts or people become unavailable.",
  ],
  [
    "Work record",
    "Record completed steps as the work progresses. Include the part identifiers and the date of installation so later teams can identify what changed without reopening the equipment.",
    "If you need to change the plan, update the request with the reason and the revised schedule. Inform anyone whose work depends on the original schedule.",
    "Before sending the equipment for verification, check that the record names the technician and contains enough detail for a colleague to verify the result independently.",
  ],
  [
    "Verification",
    "Return to the symptoms recorded at intake. Test the equipment under the conditions that exposed the symptoms, then record the setup and the result for each check.",
    "Check the functions affected by the repair before assigning a return time. Record unresolved problems and agree with the owner on what must happen before the equipment returns to service.",
    "Ask the receiving team to confirm that the record answers their handover questions. Send the next review date to the request owner if a follow-up check is needed.",
  ],
  [
    "Closure",
    "Tell the requester what work was completed and when the equipment can return to service. Share any follow-up checks with the people who will perform them.",
    "Mark the request closed once the handover is acknowledged and the service record contains the final verification. Link any follow-up request to the same equipment identifier.",
    "The owner reviews the closed request for missing records. The team uses repeated issues to decide which maintenance procedures it should review next.",
  ],
];

const report = {
  title: "Workshop maintenance report",
  subtitle: "Inspection and handover procedure",
  titleStyle: "cover",
  blocks: [
    { kind: "heading", level: 1, text: "Working through a maintenance request" },
    { kind: "paragraph", text: "Use this procedure to document a request from intake through return to service. The request owner keeps the record current and confirms that each handoff has an assigned person." },
    ...workflow.flatMap(([heading, ...paragraphs]) => [
      { kind: "heading", level: 2, text: heading },
      ...paragraphs.map((text) => ({ kind: "paragraph", text })),
    ]),
  ],
};

const jobs = {
  "expense-policy-default": policy,
  "expense-policy-designed": {
    ...policy,
    page: { marginsPt: { top: 54, bottom: 60, left: 60, right: 60 } },
    design: { bodySizePt: 11.5, titleSizePt: 27, heading1SizePt: 15.5, lineHeight: 1.08, headingBeforePt: 13, headingAfterPt: 5, titleRule: false },
  },
  "maintenance-report-default": report,
  "maintenance-report-designed": {
    ...report,
    page: { marginsPt: { top: 68, bottom: 76, left: 78, right: 78 } },
    design: {
      bodySizePt: 12, titleSizePt: 33, heading1SizePt: 19, heading2SizePt: 14.5, lineHeight: 1.14,
      paragraphAfterPt: 7, headingBeforePt: 13, headingAfterPt: 4, titleAlignment: "center", titleRule: false,
    },
  },
};

await mkdir(out, { recursive: true });
for (const [name, spec] of Object.entries(jobs)) {
  const result = await buildDocument(spec, { render: "never" });
  assert(result.ok, result.feedback ?? JSON.stringify(result));
  await writeFile(join(out, `${name}.docx`), result.bytes);
}
