import { defineEval } from "eve/evals";

import { createdFile, readBack } from "./helpers";
import { gradeCapturedFile } from "./quality/saved-file";

export default defineEval({
  description: "create_document writes a .docx and read_text reads it back.",
  async test(t) {
    const turn = await t.send("fixture: document");
    t.succeeded();
    t.calledTool("office__create_document", { output: createdFile("docx"), count: 1 });
    t.calledTool("office__read_text", { output: readBack("docx", "Supplier review 2026"), count: 1 });
    if (t.target.kind === "local") {
      const call = turn.toolCalls.find((entry) => entry.name === "office__create_document" && createdFile("docx")(entry.output));
      if (!call) return;
      const saved = await gradeCapturedFile(
        { id: "fixture-document", tool: "office__create_document", prompt: "Write Supplier review 2026.", expect: ["Supplier review 2026"] },
        turn.sessionId,
        call,
      );
      t.score({ score: saved.items.length === 0 ? 1 : 0, message: saved.items.join("; "), metadata: { ...saved } }).label("savedFile").gate();
    }
  },
});
