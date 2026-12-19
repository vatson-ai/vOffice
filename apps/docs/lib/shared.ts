import { createGetUrl } from "fumadocs-core/source";

export const appName = "Vatson Office";
export const siteUrl = "https://office.vatson.ai";
export const tagline = "Word, Excel, PowerPoint and CSV files for AI agents.";
export const githubUrl = "https://github.com/vatson-ai/vOffice";
export const npmUrl = "https://www.npmjs.com/package/@vatsonai/office-mcp";
export const docsRoute = "/docs";
export const docsImageRoute = "/og/docs";

/** Where a docs page lives in the repository, for the "edit on GitHub" link. */
export const docsSourceUrl = `${githubUrl}/blob/main/apps/docs/content/docs`;

const getImageUrl = createGetUrl(docsImageRoute);

export function getPageImageUrl(page: { slugs: string[]; locale?: string }) {
  const segments = [...page.slugs, "image.png"];
  return { segments, url: getImageUrl(segments, page.locale) };
}
