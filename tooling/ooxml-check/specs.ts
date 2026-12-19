// Every example spec in the repository, by format: the specs office-spec
// ships as examples, the scorecard briefs, the gallery and benchmark specs the compiler tests reproduce from, and the
// Hungarian locale fixture. The README samples are checked as the committed
// files under docs/assets/samples/files.

import { EXAMPLE_DECK_SPEC, EXAMPLE_DOCUMENT_SPEC, EXAMPLE_WORKBOOK_SPEC, type DeckSpecInput, type DocumentSpecInput, type WorkbookSpecInput } from "@vatsonai/office-spec";

import * as benchmark from "../../packages/office-compile/__tests__/benchmark-specs.ts";
import * as gallery from "../../packages/office-compile/__tests__/gallery-specs.ts";
import { HU_WORKBOOK_SPEC } from "../../test-fixtures/hu-workbook.ts";
import { BRIEFS } from "../../evals/scorecard/briefs.ts";

export type ExampleSpec =
  | { name: string; format: "workbook"; spec: WorkbookSpecInput }
  | { name: string; format: "deck"; spec: DeckSpecInput }
  | { name: string; format: "document"; spec: DocumentSpecInput };

function formatOf(spec: Record<string, unknown>): ExampleSpec["format"] | null {
  if (Array.isArray(spec.sheets)) return "workbook";
  if (Array.isArray(spec.slides)) return "deck";
  if (Array.isArray(spec.blocks) || Array.isArray(spec.sections)) return "document";
  return null;
}

function fromModule(prefix: string, mod: Record<string, unknown>): ExampleSpec[] {
  const out: ExampleSpec[] = [];
  for (const [name, value] of Object.entries(mod)) {
    if (!value || typeof value !== "object" || Array.isArray(value)) continue;
    const format = formatOf(value as Record<string, unknown>);
    if (format) out.push({ name: `${prefix}/${name}`, format, spec: value } as ExampleSpec);
  }
  return out;
}

export function exampleSpecs(): ExampleSpec[] {
  return [
    { name: "office-spec/EXAMPLE_WORKBOOK_SPEC", format: "workbook", spec: EXAMPLE_WORKBOOK_SPEC },
    { name: "office-spec/EXAMPLE_DECK_SPEC", format: "deck", spec: EXAMPLE_DECK_SPEC },
    { name: "office-spec/EXAMPLE_DOCUMENT_SPEC", format: "document", spec: EXAMPLE_DOCUMENT_SPEC },
    ...BRIEFS.map((b) => ({ name: `brief/${b.id}`, format: b.format, spec: b.spec }) as ExampleSpec),
    ...fromModule("gallery", gallery),
    ...fromModule("benchmark", benchmark),
    { name: "fixture/hu-workbook", format: "workbook", spec: HU_WORKBOOK_SPEC },
  ];
}
