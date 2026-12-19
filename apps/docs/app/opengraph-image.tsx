import { ogImage, ogSize } from "@/lib/og";

export const alt = "vOffice: real Office files, made by your agent";
export const size = ogSize;
export const contentType = "image/png";

export default function Image() {
  return ogImage({
    title: "Real Office files, made by your agent.",
    description: "Word, Excel, PowerPoint and CSV for AI agents.",
    kicker: "office.vatson.ai",
  });
}
