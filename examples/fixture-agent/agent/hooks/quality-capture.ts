import { calls } from "eve/events";
import { defineHook } from "eve/hooks";

import { CAPTURE_DIR_ENV, collectCapture, publishCapture, savedOutput } from "../lib/quality-capture";

export default defineHook({
  events: {
    async "turn.settled"(event, ctx) {
      const dir = process.env[CAPTURE_DIR_ENV];
      if (!dir || event.data.outcome !== "completed") return;
      const latest = new Map<string, { callId: string; path: string; filename: string }>();
      for (const call of calls(ctx.view, { kind: "tool", turnId: event.data.turnId })) {
        const file = savedOutput(call.name, call.output);
        if (file) latest.set(call.name, { ...file, callId: call.callId });
      }
      if (!latest.size) return;
      const sandbox = await ctx.getSandbox();
      for (const { callId, path, filename } of latest.values()) {
        if (path !== sandbox.resolvePath(`office/${filename}`)) continue;
        const stream = await sandbox.readFile({ path });
        if (stream) await publishCapture(dir, ctx.session.id, callId, await collectCapture(stream));
      }
    },
  },
});
