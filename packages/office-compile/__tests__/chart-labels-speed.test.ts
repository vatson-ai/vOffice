import { describe, expect, it } from "vitest";
import { sliceLabels } from "../src/pptx/round-chart";
import { stackLabels } from "../src/pptx/stack-labels";

// A search that starts again at each opening tag takes seconds on these, a plain one milliseconds.
const REPEATS = 60_000;
const LIMIT_MS = 2000;

const many = (tag: string) => tag.repeat(REPEATS);
const stacked = (body: string) => `<c:barChart><c:grouping val="stacked"/>${body}</c:barChart>`;
const pie = (body: string) => `<c:pieChart>${body}</c:pieChart>`;

describe("deck chart labels on broken chart parts", () => {
  it.each([
    ["bar charts that never end", () => stackLabels(many("<c:barChart>"))],
    ["series that never end", () => stackLabels(stacked(many("<c:ser>")))],
    ["labels without a number format", () => stackLabels(stacked(many("<c:dLbls>")))],
    ["series labels that never end", () => stackLabels(stacked(`<c:ser><c:spPr><a:solidFill><a:srgbClr val="112233"/></a:solidFill></c:spPr>${many("<c:dLbls>")}</c:ser>`))],
    ["cached values that never end", () => stackLabels(stacked(`<c:ser>${many("<c:val>")}</c:ser>`))],
    ["pies that never end", () => sliceLabels(many("<c:pieChart>"))],
    ["slices that never end", () => sliceLabels(pie(many('<c:dPt><c:idx val="0"/>')))],
    ["slice labels that never end", () => sliceLabels(pie(many('<c:dLbl><c:idx val="0"/>')))],
  ])("%s take no extra time", (_name, run) => {
    const start = performance.now();
    run();
    expect(performance.now() - start).toBeLessThan(LIMIT_MS);
  });
});
