import { readFileSync } from "node:fs";
import { join } from "node:path";
import { describe, expect, it } from "vitest";

import createDeck from "../extension/tools/create_deck";
import createDocument from "../extension/tools/create_document";
import createWorkbook from "../extension/tools/create_workbook";
import editDeck from "../extension/tools/edit_deck";
import editDocument from "../extension/tools/edit_document";
import editWorkbook from "../extension/tools/edit_workbook";

// What the model reads before it acts: the rules that the scenario runs showed
// it needs (files are made with the tools, never by hand; a requested file is
// a file, not chat text; edits anchor on what was read; own files are
// re-created, not edited).

const skill = readFileSync(join(__dirname, "../extension/skills/office-files/SKILL.md"), "utf8").replace(/\s+/g, " ");
const description = (t: unknown) => (t as { description: string }).description;

describe("tool guidance", () => {
  it("the skill forbids hand-built Office files and chat-only answers to a file request", () => {
    expect(skill).toMatch(/Never write a \.docx, \.xlsx or \.pptx with bash, zip, Python or by hand/);
    expect(skill).toMatch(/the answer is the file: call the tool/);
    expect(skill).toMatch(/Never unzip a file to inspect it/);
    expect(skill).toMatch(/a "monthly report" is a document, not a deck/);
    expect(skill).toMatch(/ask instead only when you cannot tell which file they want/);
    expect(skill).toMatch(/PMT`, `IPMT` and `PPMT` for a loan/);
  });

  it("the skill says to read before an edit, never to repeat a done edit, and to re-create own files", () => {
    expect(skill).toMatch(/Anchor only on text you saw/);
    expect(skill).toMatch(/Do not run the same plan again/);
    expect(skill).toMatch(/never send a made-up anchor to get that list/);
  });

  it("the skill forbids legal citations and statutory figures the request did not give", () => {
    expect(skill).toMatch(/No laws, section numbers \(`Mt\. 122\. §`\), statutory periods, rates or limits they did not give/);
    expect(skill).toMatch(/never call an edit tool on a file you made/i);
  });

  it("each create tool says it is the way to make its file and names what it can do", () => {
    for (const [tool, words] of [
      [createDocument, ["table of contents", "footnotes", "tracked changes", "comments", "sections"]],
      [createWorkbook, ["formulas", "tables", "charts", "conditional formats"]],
      [createDeck, ["chart", "table", "timeline", "cards"]],
    ] as const) {
      const d = description(tool);
      for (const w of words) expect(d).toContain(w);
      expect(d).toMatch(/never build .* with bash, zip or code/i);
      expect(d).toMatch(/call this tool; do not answer with the text/i);
    }
  });

  it("reads before edits and describes targeted preview repairs", () => {
    expect(description(editWorkbook)).toMatch(/Only for a file the person gave you.*read_text or dryRun/);
    expect(description(editDeck)).toMatch(/For a file the person gave you.*read_text or dryRun/);
    expect(description(editDeck)).toMatch(/fit_text_box.*preview_file/);
    expect(description(editDocument)).toMatch(/For a file the person gave you.*read_text or dryRun/);
    expect(description(editDocument)).toMatch(/remove_page_break.*preview_file/);
  });
});
