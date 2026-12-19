// Agent Skills (a folder with a SKILL.md) for agents that reach the eleven
// tools through the MCP server: one skill for every Office file, and one per
// format that keeps only the parts of the guide that format needs. The rules
// are cut from officeGuide(), so a skill never contradicts the guide; each
// skill also links to its playbooks (src/playbooks), shipped as files in its
// references/ folder. tooling/skills-write.mjs writes them to skills/;
// __tests__/skills.test.ts checks the files are up to date.

import { GENERIC_GUIDE_HOST, officeGuide } from "./guide";
import { officePlaybooks, type Playbook, playbookMarkdown, type PlaybookSkill } from "./playbooks";

export interface OfficeSkill {
  /** Folder name and the `name` in the front matter. */
  name: string;
  /** When an agent should load the skill. */
  description: string;
  /** The whole SKILL.md, front matter included. */
  content: string;
  /** Other files of the skill folder, by path inside it: the playbooks in references/. */
  files: { path: string; content: string }[];
}

const COMMON = ["Always the tools", "How it works", "Edit, don't rebuild", "Check before you deliver", "Dates", "Facts", "Missing facts"];

interface FormatSkill {
  name: string;
  title: string;
  description: string;
  sections: string[];
}

const FORMATS: FormatSkill[] = [
  {
    name: "office-excel",
    title: "Excel workbooks",
    description: "Use when the person asks for an Excel workbook or a spreadsheet (a budget, a forecast, a cash plan, a price list, a tracker), or wants an .xlsx file read, checked or changed.",
    sections: [...COMMON, "Workbooks", "Matching an example file", "Reading files"],
  },
  {
    name: "office-word",
    title: "Word documents",
    description: "Use when the person asks for a Word document (a letter, a report, a policy, minutes, a memo, a quote, a contract draft), or wants a .docx file read, redlined or changed.",
    sections: [...COMMON, "Documents", "Matching an example file", "Reading files", "Writing"],
  },
  {
    name: "office-powerpoint",
    title: "PowerPoint decks",
    description: "Use when the person asks for a PowerPoint deck or slides (a pitch, a review, a board update, a plan for a meeting), or wants a .pptx file read or changed.",
    sections: [...COMMON, "Decks", "Matching an example file", "Reading files", "Writing"],
  },
  {
    name: "office-csv",
    title: "CSV files",
    description: "Use when the person asks for a CSV file of rows for another system to import, or wants a .csv file read.",
    sections: ["Always the tools", "How it works", "Dates", "Facts", "CSV", "Reading files"],
  },
  {
    name: "office-pdf",
    title: "PDF files",
    description: "Use when the person asks for a PDF of a Word document, an Excel workbook or a PowerPoint deck, to send or to print.",
    sections: ["Always the tools", "How it works", "Check before you deliver", "PDF"],
  },
];

const SETUP = `## Setup

These tools come from the Vatson Office MCP server. If your client does not
list \`create_workbook\`, \`create_document\` and the others, add the server
once, for example:

\`\`\`bash
claude mcp add office -- npx -y @vatsonai/office-mcp --out ./office-output
\`\`\`

Other clients: run \`npx -y @vatsonai/office-mcp --out <folder>\` as an stdio
MCP server. No API key and no network access are needed.
`;

function sectionsOf(guide: string): { intro: string; sections: Map<string, string> } {
  const parts = guide.split(/^## /m);
  const intro = parts[0] ?? "";
  const sections = new Map<string, string>();
  for (const part of parts.slice(1)) {
    const title = part.slice(0, part.indexOf("\n"));
    sections.set(title, `## ${part.replace(/\n+$/, "")}\n`);
  }
  return { intro, sections };
}

/** The "Playbooks" section of a SKILL.md: one row per job, linked to its reference file. */
function playbookSection(playbooks: Playbook[]): string {
  if (playbooks.length === 0) return "";
  const rows = playbooks.map((p) => `| ${p.when} | [${p.title}](references/${p.name}.md) |`);
  return [
    "## Playbooks",
    "",
    "Before you start one of these jobs, read its playbook: what the finished file",
    "holds, the steps, the checks, and a complete example call.",
    "",
    "| The job | Read |",
    "|---|---|",
    ...rows,
    "",
  ].join("\n");
}

function playbookFiles(playbooks: Playbook[]): { path: string; content: string }[] {
  const all = officePlaybooks();
  return playbooks.map((p) => ({ path: `references/${p.name}.md`, content: playbookMarkdown(p, all) }));
}

function skillFile(name: string, description: string, body: string): string {
  return `---\nname: ${name}\ndescription: ${description}\n---\n\n${body.replace(/\n+$/, "")}\n`;
}

/** The Office skills: `office-files` with the whole guide, and one skill per format. */
export function officeSkills(): OfficeSkill[] {
  const guide = officeGuide(GENERIC_GUIDE_HOST);
  const { intro, sections } = sectionsOf(guide);
  const all: OfficeSkill[] = [];
  const allDescription =
    "Use when the person asks for an Excel workbook, a PowerPoint deck, a Word document, a CSV or a PDF, attaches a .docx, .xlsx, .pptx or .csv file and wants it read, checked or changed, or gives an example file whose look or writing a new file should match.";
  const every = officePlaybooks();
  all.push({
    name: "office-files",
    description: allDescription,
    content: skillFile("office-files", allDescription, `${guide.replace(/\n+$/, "")}\n\n${playbookSection(every)}\n${SETUP}`),
    files: playbookFiles(every),
  });
  for (const format of FORMATS) {
    const playbooks = officePlaybooks().filter((p) => p.skill === (format.name as PlaybookSkill));
    const body = [
      `# ${format.title}`,
      "",
      intro.replace(/^# .*\n+/, "").replace(/\n+$/, ""),
      "",
      ...format.sections.map((title) => {
        const text = sections.get(title);
        if (!text) throw new Error(`The guide has no section "${title}".`);
        return text;
      }),
      ...(playbooks.length ? [playbookSection(playbooks)] : []),
      SETUP,
    ].join("\n");
    all.push({ name: format.name, description: format.description, content: skillFile(format.name, format.description, body), files: playbookFiles(playbooks) });
  }
  return all;
}
