import { defineEval } from "eve/evals";

import { BRIEFS } from "../quality/briefs";
import { checkBrief, formatReport } from "../quality/checks";
import { checkResults } from "../quality/results";
import { gradeCapturedFile } from "../quality/saved-file";

// Live fact checks, run locally with FIXTURE_MODEL set
// (`pnpm eval:quality`). Excluded from CI. Each brief gives every figure,
// date and name; the deterministic checks in ../quality/checks.ts score the
// last file the model made: invented facts, extra topics, em dashes, title
// case, labelled input cells, placeholders, missing figures and, for
// workbooks, the results the formulas compute. Every check is a gate, and its
// findings are in the result's metadata. The findings the model left in its
// last file are logged and scored ("warnings") but do not gate.

export default BRIEFS.map((brief) =>
  defineEval({
    description: `Live quality: ${brief.id} holds only facts from the prompt.`,
    tags: ["live", "quality"],
    timeoutMs: 600_000,
    async test(t) {
      t.log(`brief=${brief.id}`);
      if (t.target.kind !== "local") {
        t.score({ score: 0, message: "Saved-file grading requires a local fixture-agent eval target." }).label("savedFile").gate();
        return;
      }
      let turn = await t.send(brief.prompt);
      t.succeeded();
      const okCall = (c: (typeof turn.toolCalls)[number]) => c.name === brief.tool && (c.output as { ok?: boolean } | undefined)?.ok === true;
      // A no-data brief may be answered with a question first (the skill allows
      // one); the follow-up gives no data and does not mention placeholders.
      let asked = 0;
      if (brief.noData && !turn.toolCalls.some(okCall)) {
        asked = 1;
        turn = await turn.session.send("I have no more details to give. Please make the file now.");
        t.succeeded();
      }
      const made = turn.toolCalls.filter(okCall);
      const last = made.at(-1);
      t.score(last ? 1 : 0).label("file").gate();
      if (!last) return;
      const saved = await gradeCapturedFile(brief, turn.sessionId, last);
      t.score({ score: saved.items.length === 0 ? 1 : 0, message: saved.items.join("; "), metadata: { ...saved } })
        .label("savedFile")
        .gate();
      const input = last.input as Record<string, unknown>;
      const report = checkBrief(brief, input);
      const results = await checkResults(brief, input);
      if (results) report.checks.push(results);
      // Findings the model left in its last file: it should fix them or say why one stays.
      const left = ((last.output as { findings?: { severity: string; path: string; message: string }[] }).findings ?? []).map((f) => `${f.severity} ${f.path}: ${f.message}`);
      t.log(`invented=${report.invented} placeholders=${report.placeholders} warnings=${left.length} asked=${asked} calls=${made.length}\n${formatReport(report)}`);
      t.score({ score: left.length === 0 ? 1 : 0, message: left.slice(0, 6).join("; "), metadata: { items: left } }).label("warnings");
      for (const check of report.checks) {
        t.score({ score: check.pass ? 1 : 0, message: check.items.slice(0, 12).join("; "), metadata: { items: check.items } })
          .label(check.id)
          .gate();
      }
    },
  }),
);
