import type { DeckSpecInput, DocumentSpecInput, WorkbookSpecInput } from "@vatsonai/office-spec";

// Scorecard briefs: a business request each, with a hand-written spec, so the
// compilers, renders and scans are scored with no model call. Six English
// briefs and three in Central European locales (Czech, Polish, Hungarian),
// which test language tags, number formats and diacritics. All content is
// made up for this set.

interface BriefBase {
  id: string;
  /** What the person asked for, in one line. */
  brief: string;
  /** Native charts the brief asks for: the scorecard counts chart parts against it. */
  expectCharts: number;
}

export interface WorkbookBrief extends BriefBase {
  format: "workbook";
  spec: WorkbookSpecInput;
}

export interface DeckBrief extends BriefBase {
  format: "deck";
  spec: DeckSpecInput;
}

export interface DocumentBrief extends BriefBase {
  format: "document";
  spec: DocumentSpecInput;
}

export type Brief = WorkbookBrief | DeckBrief | DocumentBrief;

const MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];

const CASH_PLAN: WorkbookSpecInput = {
  locale: "en-US",
  title: "Cash plan 2027",
  styles: [
    { id: "h1", bold: true, fontSize: 14 },
    { id: "eur", numFmt: '#,##0 "EUR"' },
    { id: "pct", numFmt: "0.0%" },
  ],
  names: [
    { name: "OpeningCash", ref: "'Inputs'!$B$3" },
    { name: "FirstRevenue", ref: "'Inputs'!$B$4" },
    { name: "Growth", ref: "'Inputs'!$B$5" },
    { name: "CostShare", ref: "'Inputs'!$B$6" },
    { name: "FixedCosts", ref: "'Inputs'!$B$7" },
  ],
  sheets: [
    {
      name: "Inputs",
      columns: [
        { col: "A", width: 34 },
        { col: "B", width: 14 },
      ],
      cells: [
        { ref: "A1", value: "Inputs", style: "h1" },
        { ref: "A3", value: "Opening cash (EUR)", role: "label" },
        { ref: "B3", value: 40_000, role: "input", style: "eur" },
        { ref: "A4", value: "Revenue in January (EUR)", role: "label" },
        { ref: "B4", value: 30_000, role: "input", style: "eur" },
        { ref: "A5", value: "Revenue growth per month", role: "label" },
        { ref: "B5", value: 0.03, role: "input", style: "pct" },
        { ref: "A6", value: "Variable costs (share of revenue)", role: "label" },
        { ref: "B6", value: 0.55, role: "input", style: "pct" },
        { ref: "A7", value: "Fixed costs per month (EUR)", role: "label" },
        { ref: "B7", value: 11_000, role: "input", style: "eur" },
      ],
    },
    {
      name: "Plan",
      freeze: { rows: 1, cols: 1 },
      tables: [
        {
          name: "Plan",
          at: "A1",
          banded: true,
          columns: [
            { header: "Month", width: 10 },
            { header: "Opening cash", numFmt: '#,##0 "EUR"', role: "calc", width: 16 },
            { header: "Revenue", numFmt: '#,##0 "EUR"', role: "calc", width: 16 },
            { header: "Variable costs", numFmt: '#,##0 "EUR"', role: "calc", width: 16 },
            { header: "Fixed costs", numFmt: '#,##0 "EUR"', role: "calc", width: 16 },
            { header: "Closing cash", numFmt: '#,##0 "EUR"', role: "total", width: 16 },
          ],
          rows: MONTHS.map((m, i) => {
            const r = i + 2;
            return [
              m,
              { formula: i === 0 ? "OpeningCash" : `F${r - 1}` },
              { formula: i === 0 ? "FirstRevenue" : `C${r - 1}*(1+Growth)` },
              { formula: `C${r}*CostShare` },
              { formula: "FixedCosts" },
              { formula: `B${r}+C${r}-D${r}-E${r}` },
            ];
          }),
        },
      ],
      charts: [
        {
          type: "line",
          title: "Closing cash rises every month",
          anchor: "H2",
          widthCols: 8,
          heightRows: 16,
          categories: "'Plan'!$A$2:$A$13",
          series: [{ name: "Closing cash", values: "'Plan'!$F$2:$F$13" }],
          yAxis: { numFmt: '#,##0 "EUR"' },
          legend: "none",
        },
      ],
    },
  ],
};

const budgetLines: [string, number, number][] = [
  ["Salaries", 42_000, 43_500],
  ["Software", 3_000, 2_400],
  ["Travel", 2_500, 3_900],
  ["Office", 6_000, 6_000],
  ["Marketing", 4_500, 5_100],
];

const BUDGET: WorkbookSpecInput = {
  locale: "en-GB",
  title: "Budget and actual, October 2027",
  styles: [{ id: "pct", numFmt: "0.0%" }],
  names: [{ name: "FlagAbove", ref: "'Budget'!$B$10", comment: "Variance share above which a line is flagged" }],
  sheets: [
    {
      name: "Budget",
      freeze: { rows: 1, cols: 1 },
      tables: [
        {
          name: "Lines",
          at: "A1",
          banded: true,
          totalsRow: true,
          columns: [
            { header: "Cost line", width: 36 },
            { header: "Budget", numFmt: '#,##0 "EUR"', role: "input", width: 14, total: "sum" },
            { header: "Actual", numFmt: '#,##0 "EUR"', role: "input", width: 14, total: "sum" },
            { header: "Variance", numFmt: '#,##0 "EUR"', role: "calc", width: 14, total: "sum" },
            { header: "Variance %", numFmt: "0.0%", role: "calc", width: 12, total: "none" },
            { header: "Flag", role: "calc", width: 14, total: "none" },
          ],
          rows: budgetLines.map(([line, budget, actual], i) => {
            const r = i + 2;
            return [line, budget, actual, { formula: `C${r}-B${r}` }, { formula: `IF(B${r}=0,0,D${r}/B${r})` }, { formula: `IF(E${r}>FlagAbove,"Over budget","")` }];
          }),
        },
      ],
      cells: [
        { ref: "A10", value: "Flag lines over budget by more than", role: "label" },
        { ref: "B10", value: 0.1, role: "input", style: "pct" },
      ],
      charts: [
        {
          type: "column",
          title: "Travel and marketing ran over budget",
          anchor: "H2",
          widthCols: 8,
          heightRows: 16,
          categories: "'Budget'!$A$2:$A$6",
          series: [
            { name: "Budget", values: "'Budget'!$B$2:$B$6", color: "9CA3AF" },
            { name: "Actual", values: "'Budget'!$C$2:$C$6", color: "1F4E79" },
          ],
          yAxis: { numFmt: '#,##0 "EUR"' },
          legend: "bottom",
        },
      ],
    },
  ],
};

const SALES_REVIEW: DeckSpecInput = {
  lang: "en-US",
  title: "Q2 sales review",
  theme: { colors: { accent: "1D4ED8" } },
  footer: "Q2 sales review",
  slides: [
    { kind: "title", title: "Q2 sales review", subtitle: "Sales team meeting" },
    {
      kind: "stat",
      title: "Revenue beat the Q2 target by 150,000 EUR",
      stats: [
        { value: "1.25M EUR", caption: "Q2 revenue" },
        { value: "48", caption: "New customers" },
        { value: "4%", caption: "Customer churn" },
      ],
    },
    {
      kind: "chart",
      title: "Each quarter of the year beat the one before",
      chart: {
        type: "column",
        categories: ["Q3 last year", "Q4 last year", "Q1", "Q2"],
        series: [{ name: "Revenue", values: [0.98, 1.04, 1.12, 1.25] }],
        numFmt: "0.00",
        unit: "EUR million",
        showValues: true,
      },
      takeaway: "Revenue grew in each of the last four quarters.",
    },
    {
      kind: "table",
      title: "North brought in the most revenue",
      columns: ["Region", "Revenue (EUR)", "New customers"],
      rows: [
        ["North", 520_000, 19],
        ["South", 410_000, 16],
        ["West", 320_000, 13],
        ["Total", 1_250_000, 48],
      ],
      highlightLastRow: true,
    },
    {
      kind: "timeline",
      title: "The referral programme starts in four steps",
      steps: [
        { label: "Week 1", title: "Hire", body: "One more account manager" },
        { label: "Week 2", title: "Brief", body: "Rules and rewards agreed" },
        { label: "Week 4", title: "Launch", body: "First invitations sent" },
        { label: "Week 8", title: "Review", body: "Referrals counted" },
      ],
    },
    { kind: "closing", title: "Please approve a referral budget of 15,000 EUR", subtitle: "Decision needed today" },
  ],
};

const BOARD_UPDATE: DeckSpecInput = {
  lang: "en-GB",
  title: "Board update",
  theme: { colors: { accent: "0F766E" } },
  slides: [
    { kind: "title", title: "Board update", subtitle: "Annual recurring revenue, customers and runway" },
    {
      kind: "bullets",
      title: "Recurring revenue reached 3.4 million EUR",
      bullets: ["Up from 2.9 million EUR at the end of last year", "12 enterprise customers", "Cash runway of 18 months"],
    },
    {
      kind: "chart",
      title: "Enterprise customers bring most of the revenue",
      chart: {
        type: "pie",
        categories: ["Enterprise", "Mid-market", "Small business"],
        series: [{ name: "Share of revenue", values: [0.58, 0.27, 0.15] }],
        numFmt: "0%",
        showValues: true,
      },
    },
    {
      kind: "twoColumn",
      title: "One risk and one request",
      left: { heading: "Risk", bullets: ["A large customer renewal is due in March"] },
      right: { heading: "Request", bullets: ["Open a sales office in Warsaw"] },
    },
    { kind: "closing", title: "Do you approve the Warsaw sales office?" },
  ],
};

const EXPENSE_POLICY: DocumentSpecInput = {
  lang: "en-GB",
  title: "Expense claims policy",
  subtitle: "For all employees",
  footer: "Expense claims policy",
  blocks: [
    { kind: "heading", level: 1, text: "Purpose" },
    { kind: "paragraph", text: "This policy says how to claim back money you spent for the company, and who approves each claim." },
    { kind: "heading", level: 1, text: "Rules" },
    {
      kind: "list",
      style: "number",
      items: [
        "Submit each claim within 30 days of the expense.",
        "Attach a receipt or invoice for every item over 25 EUR.",
        "Alcohol is not refunded.",
        "Book travel in economy class.",
      ],
    },
    { kind: "heading", level: 2, text: "What to attach" },
    {
      kind: "list",
      style: "bullet",
      items: ["A receipt or invoice for each item over 25 EUR", "The project or customer the cost belongs to", "The names of guests, for a business meal"],
    },
    { kind: "heading", level: 1, text: "Approval limits" },
    {
      kind: "table",
      columns: ["Amount", "Approver"],
      rows: [
        ["Up to 500 EUR", "Line manager"],
        ["Up to 5,000 EUR", "Finance director"],
        ["Above 5,000 EUR", "Managing director"],
      ],
      caption: "Who approves a claim",
    },
  ],
};

const MINUTES: DocumentSpecInput = {
  lang: "en-US",
  title: "Minutes of the operations meeting",
  blocks: [
    { kind: "paragraph", text: [{ text: "Present: ", bold: true }, "operations lead, finance manager, two shift supervisors."] },
    { kind: "heading", level: 1, text: "Decisions" },
    { kind: "list", style: "number", items: ["Move the night shift start to 22:00.", "Order two spare pallet trucks.", "Review overtime every Friday."] },
    { kind: "heading", level: 1, text: "Actions" },
    {
      kind: "table",
      columns: ["Action", "Owner", "Due"],
      rows: [
        ["Update the shift plan", "Operations lead", "Friday"],
        ["Request quotes for pallet trucks", "Finance manager", "Next meeting"],
        ["Send overtime report", "Shift supervisors", "Every Friday"],
      ],
    },
    { kind: "heading", level: 1, text: "Next meeting" },
    { kind: "paragraph", text: "Same room, same time, in two weeks." },
  ],
};

const CZ_DECK: DeckSpecInput = {
  lang: "cs-CZ",
  title: "Prodeje e-shopu v prvním pololetí",
  theme: { colors: { accent: "B91C1C" } },
  slides: [
    { kind: "title", title: "Prodeje e-shopu v prvním pololetí", subtitle: "Podklad pro poradu vedení" },
    {
      kind: "stat",
      title: "Tržby vzrostly o 18 % proti loňsku",
      stats: [
        { value: "8,4 mil. Kč", caption: "Tržby za pololetí" },
        { value: "3 120", caption: "Nových zákazníků" },
      ],
    },
    {
      kind: "chart",
      title: "Nejsilnější měsíc byl červen",
      chart: {
        type: "line",
        categories: ["leden", "únor", "březen", "duben", "květen", "červen"],
        series: [{ name: "Tržby (mil. Kč)", values: [1.1, 1.2, 1.3, 1.4, 1.6, 1.8] }],
        numFmt: "0.0",
        unit: "mil. Kč",
      },
      takeaway: "Tržby rostly každý měsíc.",
    },
    {
      kind: "bullets",
      title: "Co navrhujeme na druhé pololetí",
      bullets: ["Rozšířit sortiment zahradního nábytku", "Zkrátit dodání na dva pracovní dny", "Spustit věrnostní program"],
    },
    { kind: "closing", title: "Prosíme o schválení rozpočtu na věrnostní program" },
  ],
};

const agingRows: [string, string, number, number][] = [
  ["FV/2027/031", "Hurtownia Mazur", 18_400, 12],
  ["FV/2027/044", "Piekarnia Złoty Kłos", 6_250, 41],
  ["FV/2027/052", "Biuro Rachunkowe Nowak", 2_900, 75],
  ["FV/2027/058", "Sklep Rowerowy Wiatr", 11_300, 104],
];

const PL_RECEIVABLES: WorkbookSpecInput = {
  locale: "pl-PL",
  title: "Należności według wieku",
  sheets: [
    {
      name: "Należności",
      freeze: { rows: 1, cols: 0 },
      tables: [
        {
          name: "Naleznosci",
          at: "A1",
          banded: true,
          totalsRow: true,
          columns: [
            { header: "Faktura", width: 14 },
            { header: "Klient", width: 26 },
            { header: "Kwota", numFmt: '#,##0.00 "zł"', role: "input", width: 14, total: "sum" },
            { header: "Dni po terminie", numFmt: "0", role: "input", width: 16, total: "none" },
            { header: "Przedział", role: "calc", width: 14, total: "none" },
          ],
          rows: agingRows.map(([inv, client, amount, days], i) => {
            const r = i + 2;
            return [inv, client, amount, days, { formula: `IF(D${r}<=30,"0-30",IF(D${r}<=60,"31-60",IF(D${r}<=90,"61-90","ponad 90")))` }];
          }),
        },
      ],
      cells: [
        { ref: "G1", value: "Przedział", role: "header" },
        { ref: "H1", value: "Kwota", role: "header" },
        ...["0-30", "31-60", "61-90", "ponad 90"].flatMap((bucket, i) => [
          { ref: `G${i + 2}`, value: bucket, role: "label" as const },
          { ref: `H${i + 2}`, formula: `SUMIF($E$2:$E$5,G${i + 2},$C$2:$C$5)`, role: "calc" as const, style: { numFmt: '#,##0.00 "zł"' } },
        ]),
      ],
      columns: [
        { col: "G", width: 14 },
        { col: "H", width: 14 },
      ],
      charts: [
        {
          type: "column",
          title: "Najwięcej należności jest w przedziale 0-30 dni",
          anchor: "G8",
          widthCols: 7,
          heightRows: 15,
          categories: "'Należności'!$G$2:$G$5",
          series: [{ name: "Kwota", values: "'Należności'!$H$2:$H$5", color: "1F4E79" }],
          yAxis: { numFmt: '#,##0 "zł"' },
          legend: "none",
        },
      ],
    },
  ],
};

const HU_POLICY: DocumentSpecInput = {
  lang: "hu-HU",
  title: "Távmunka szabályzat",
  subtitle: "A cég minden munkatársára érvényes",
  blocks: [
    { kind: "heading", level: 1, text: "A szabályzat célja" },
    { kind: "paragraph", text: "Ez a szabályzat leírja, ki és milyen feltételekkel dolgozhat otthonról, és ki hagyja jóvá a kéréseket." },
    { kind: "heading", level: 1, text: "Szabályok" },
    {
      kind: "list",
      style: "number",
      items: ["Hetente legfeljebb két nap távmunka kérhető.", "A kérést a közvetlen vezető hagyja jóvá.", "Munkaidőben elérhetőnek kell lenni telefonon és csevegőn.", "Céges adatot csak céges gépen szabad kezelni."],
    },
    { kind: "heading", level: 2, text: "Eszközök" },
    { kind: "list", style: "bullet", items: ["Laptop és töltő", "Fejhallgató mikrofonnal", "Hozzáférés a céges hálózathoz"] },
    { kind: "heading", level: 1, text: "Jóváhagyás" },
    {
      kind: "table",
      columns: ["Kérés", "Jóváhagyó"],
      rows: [
        ["Heti egy-két nap", "Közvetlen vezető"],
        ["Hosszabb időszak", "Ügyvezető"],
      ],
    },
  ],
};

export const BRIEFS: Brief[] = [
  { id: "en-cash-plan", format: "workbook", brief: "A 12-month cash plan with inputs and a chart of closing cash.", spec: CASH_PLAN, expectCharts: 1 },
  { id: "en-budget", format: "workbook", brief: "Budget against actual by cost line, with variance, a flag and a chart.", spec: BUDGET, expectCharts: 1 },
  { id: "en-sales-deck", format: "deck", brief: "A sales review deck with figures, a chart, a table and next steps.", spec: SALES_REVIEW, expectCharts: 1 },
  { id: "en-board-deck", format: "deck", brief: "A short board update with a revenue split and one request.", spec: BOARD_UPDATE, expectCharts: 1 },
  { id: "en-policy", format: "document", brief: "An expense claims policy with rules and approval limits.", spec: EXPENSE_POLICY, expectCharts: 0 },
  { id: "en-minutes", format: "document", brief: "Minutes of a meeting with decisions and actions.", spec: MINUTES, expectCharts: 0 },
  { id: "cs-sales-deck", format: "deck", brief: "Czech: e-shop sales for the first half year.", spec: CZ_DECK, expectCharts: 1 },
  { id: "pl-receivables", format: "workbook", brief: "Polish: receivables by age, with a chart.", spec: PL_RECEIVABLES, expectCharts: 1 },
  { id: "hu-policy", format: "document", brief: "Hungarian: a remote work policy.", spec: HU_POLICY, expectCharts: 0 },
];
