import { readFileSync } from "node:fs";
import { join } from "node:path";
import { ImageResponse } from "next/og";

import { appName } from "./shared";

const media = (path: string) => join(process.cwd(), "public/media", path);
const dataUri = (path: string, type: string) => `data:${type};base64,${readFileSync(media(path)).toString("base64")}`;

export const ogSize = { width: 1200, height: 630 };

/** The share image: the mark, a title, and a real render where there is room. */
export function ogImage({ title, description, kicker }: { title: string; description?: string; kicker: string }) {
  const mark = dataUri("logo/vatson-office-sheet.svg", "image/svg+xml");
  const slide = dataUri("samples/q3-update-3.png", "image/png");
  return new ImageResponse(
    (
      <div style={{ width: "100%", height: "100%", display: "flex", background: "#fbfaf7", color: "#14110c", position: "relative" }}>
        <div style={{ display: "flex", flexDirection: "column", justifyContent: "space-between", padding: "64px 0 64px 72px", width: 700 }}>
          <div style={{ display: "flex", alignItems: "center", gap: 14, fontSize: 30, fontWeight: 600 }}>
            <img src={mark} width={44} height={44} alt="" />
            <span>{appName}</span>
          </div>
          <div style={{ display: "flex", flexDirection: "column", gap: 20 }}>
            <div style={{ fontSize: title.length > 40 ? 58 : 70, fontWeight: 700, lineHeight: 1.02, letterSpacing: "-0.035em" }}>{title}</div>
            {description ? <div style={{ fontSize: 26, lineHeight: 1.4, color: "#5c574e" }}>{description}</div> : null}
          </div>
          <div style={{ fontSize: 22, color: "#1f6bff", fontWeight: 600 }}>{kicker}</div>
        </div>
        <div style={{ position: "absolute", right: -120, top: 120, display: "flex", transform: "rotate(2deg)", boxShadow: "0 24px 60px rgba(20,17,12,0.22)", borderRadius: 6, overflow: "hidden", background: "#fff" }}>
          <img src={slide} width={620} height={349} alt="" />
        </div>
        <div style={{ position: "absolute", left: 0, right: 0, bottom: 0, height: 10, background: "#1f6bff" }} />
      </div>
    ),
    ogSize,
  );
}
