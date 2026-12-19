import type { DeckSpecInput, DocumentSpecInput, WorkbookSpecInput } from "@vatsonai/office-spec";

// Specs of the example gallery (tooling/example-specs.mjs on the examples branch), copied as
// reproduction inputs for the defects its rendered previews showed. Keep them as they are.

export const quarterlyUpdate: DeckSpecInput = {
  lang: "en-US",
  title: "Q3 2026 update",
  company: "Harbor Bikes",
  theme: {
    headFont: "Arial",
    bodyFont: "Arial",
    colors: {
      accent: "1F4E79",
      accent2: "D97706",
    },
  },
  footer: "Harbor Bikes · Q3 2026 update",
  slides: [
    {
      kind: "title",
      title: "Q3 2026 update",
      subtitle: "Sales, service and the plan to spring",
    },
    {
      kind: "stat",
      title: "The quarter in three numbers",
      stats: [
        {
          value: "$242k",
          caption: "Revenue in Q3, up 9% on Q3 2025",
        },
        {
          value: "47%",
          caption: "Share of revenue from service and repairs",
        },
        {
          value: "4.8",
          caption: "Average customer rating out of 5",
        },
      ],
    },
    {
      kind: "chart",
      title: "Service revenue passed bike sales in September",
      takeaway: "Repairs and fittings grew every month of the quarter.",
      chart: {
        type: "column",
        categories: ["July", "August", "September"],
        series: [
          {
            name: "Bike sales",
            values: [48, 44, 39],
          },
          {
            name: "Service",
            values: [31, 38, 42],
          },
        ],
        unit: "USD thousands",
      },
    },
    {
      kind: "twoColumn",
      title: "What worked and what did not",
      left: {
        heading: "Worked",
        bullets: ["Same-day repair slots", "Fitting sessions booked online", "Loyalty card for service"],
      },
      right: {
        heading: "Did not work",
        bullets: ["Discounts on last year's models", "Saturday opening until 8 pm", "Paper flyers"],
      },
    },
    {
      kind: "bullets",
      title: "Next steps",
      bullets: [
        "Hire a second mechanic before November",
        "Move the service desk to the front of the store",
        "Agree the spring order with two suppliers by January",
      ],
    },
  ],
};

export const boardUpdate: DeckSpecInput = {
  lang: "en-US",
  title: "Board update, November 2026",
  company: "Northwind Foods",
  theme: {
    headFont: "Arial",
    bodyFont: "Arial",
    colors: {
      accent: "0F766E",
      accent2: "B45309",
    },
  },
  footer: "Northwind Foods · Board update · Confidential",
  slides: [
    {
      kind: "title",
      title: "Board update",
      subtitle: "November 2026 · Results, second plant and one decision",
    },
    {
      kind: "table",
      title: "Results to the end of October",
      columns: ["Measure", "Plan", "Actual", "Difference"],
      rows: [
        ["Revenue (USD m)", 18.4, 19.1, "+0.7"],
        ["Gross margin", "34%", "33%", "-1 pt"],
        ["Operating costs (USD m)", 4.2, 4, "-0.2"],
        ["Cash at month end (USD m)", 3.1, 3.6, "+0.5"],
      ],
      align: ["left", "right", "right", "right"],
    },
    {
      kind: "timeline",
      title: "Second plant: the road to first production",
      steps: [
        {
          label: "Dec 2026",
          title: "Lease signed",
          body: "Ten-year lease, option to buy",
        },
        {
          label: "Feb 2027",
          title: "Fit-out",
          body: "Cold store and two lines",
        },
        {
          label: "Apr 2027",
          title: "Hiring",
          body: "24 operators, 2 shift leads",
        },
        {
          label: "Jun 2027",
          title: "Trial runs",
          body: "Customer samples signed off",
        },
        {
          label: "Aug 2027",
          title: "First production",
          body: "One shift, five days",
        },
      ],
    },
    {
      kind: "bullets",
      title: "Risks we are watching",
      bullets: [
        "Packaging prices rise again in the first quarter",
        {
          text: "Two suppliers asked for new contracts",
          level: 1,
        },
        "The fit-out contractor has a full order book",
        "Hiring operators in the area takes about ten weeks",
      ],
    },
    {
      kind: "closing",
      title: "Decision for the board",
      subtitle: "Approve the second plant lease and a fit-out budget of USD 2.4 million.",
    },
  ],
};

export const budgetVsActual: WorkbookSpecInput = {
  locale: "en-US",
  title: "Budget vs actual Q3 2026",
  font: {
    name: "Arial",
    size: 10,
  },
  styles: [
    {
      id: "title",
      bold: true,
      fontSize: 14,
    },
    {
      id: "head",
      bold: true,
      fill: "E5EDF5",
      align: "right",
      border: "bottom",
    },
    {
      id: "headLeft",
      bold: true,
      fill: "E5EDF5",
      border: "bottom",
    },
    {
      id: "usd",
      numFmt: '"$"#,##0',
    },
    {
      id: "pct",
      numFmt: "0.0%",
    },
    {
      id: "total",
      bold: true,
      numFmt: '"$"#,##0',
      border: "top",
    },
    {
      id: "totalPct",
      bold: true,
      numFmt: "0.0%",
      border: "top",
    },
  ],
  sheets: [
    {
      name: "Q3 2026",
      freeze: {
        rows: 6,
        cols: 1,
      },
      columns: [
        {
          col: "A",
          width: 22,
        },
        {
          col: "B",
          width: 12,
        },
        {
          col: "C",
          width: 12,
        },
        {
          col: "D",
          width: 12,
        },
        {
          col: "E",
          width: 12,
        },
        {
          col: "F",
          width: 10,
        },
      ],
      cells: [
        {
          ref: "A1",
          value: "Operating costs: budget vs actual, Q3 2026",
          style: "title",
        },
        {
          ref: "A3",
          value: "Flag threshold (variance % above this is flagged)",
          role: "label",
        },
        {
          ref: "B3",
          value: 0.05,
          role: "input",
          style: "pct",
          note: "Agreed with the finance team",
        },
        {
          ref: "A6",
          value: "Cost line",
          style: "headLeft",
        },
        {
          ref: "B6",
          value: "Budget",
          style: "head",
        },
        {
          ref: "C6",
          value: "Actual",
          style: "head",
        },
        {
          ref: "D6",
          value: "Variance",
          style: "head",
        },
        {
          ref: "E6",
          value: "Variance %",
          style: "head",
        },
        {
          ref: "F6",
          value: "Flag",
          style: "head",
        },
        {
          ref: "A7",
          value: "Salaries",
          role: "label",
        },
        {
          ref: "B7",
          value: 182000,
          role: "input",
          style: "usd",
        },
        {
          ref: "C7",
          value: 185400,
          role: "input",
          style: "usd",
        },
        {
          ref: "D7",
          formula: "=C7-B7",
          role: "calc",
          style: "usd",
        },
        {
          ref: "E7",
          formula: "=IF(B7=0,0,D7/B7)",
          role: "calc",
          style: "pct",
        },
        {
          ref: "F7",
          formula: '=IF(ABS(E7)>$B$3,"Check","OK")',
          role: "calc",
          style: {
            align: "right",
          },
        },
        {
          ref: "A8",
          value: "Rent and utilities",
          role: "label",
        },
        {
          ref: "B8",
          value: 36000,
          role: "input",
          style: "usd",
        },
        {
          ref: "C8",
          value: 35200,
          role: "input",
          style: "usd",
        },
        {
          ref: "D8",
          formula: "=C8-B8",
          role: "calc",
          style: "usd",
        },
        {
          ref: "E8",
          formula: "=IF(B8=0,0,D8/B8)",
          role: "calc",
          style: "pct",
        },
        {
          ref: "F8",
          formula: '=IF(ABS(E8)>$B$3,"Check","OK")',
          role: "calc",
          style: {
            align: "right",
          },
        },
        {
          ref: "A9",
          value: "Marketing",
          role: "label",
        },
        {
          ref: "B9",
          value: 24000,
          role: "input",
          style: "usd",
        },
        {
          ref: "C9",
          value: 31900,
          role: "input",
          style: "usd",
        },
        {
          ref: "D9",
          formula: "=C9-B9",
          role: "calc",
          style: "usd",
        },
        {
          ref: "E9",
          formula: "=IF(B9=0,0,D9/B9)",
          role: "calc",
          style: "pct",
        },
        {
          ref: "F9",
          formula: '=IF(ABS(E9)>$B$3,"Check","OK")',
          role: "calc",
          style: {
            align: "right",
          },
        },
        {
          ref: "A10",
          value: "Software",
          role: "label",
        },
        {
          ref: "B10",
          value: 9600,
          role: "input",
          style: "usd",
        },
        {
          ref: "C10",
          value: 10100,
          role: "input",
          style: "usd",
        },
        {
          ref: "D10",
          formula: "=C10-B10",
          role: "calc",
          style: "usd",
        },
        {
          ref: "E10",
          formula: "=IF(B10=0,0,D10/B10)",
          role: "calc",
          style: "pct",
        },
        {
          ref: "F10",
          formula: '=IF(ABS(E10)>$B$3,"Check","OK")',
          role: "calc",
          style: {
            align: "right",
          },
        },
        {
          ref: "A11",
          value: "Travel",
          role: "label",
        },
        {
          ref: "B11",
          value: 12000,
          role: "input",
          style: "usd",
        },
        {
          ref: "C11",
          value: 7300,
          role: "input",
          style: "usd",
        },
        {
          ref: "D11",
          formula: "=C11-B11",
          role: "calc",
          style: "usd",
        },
        {
          ref: "E11",
          formula: "=IF(B11=0,0,D11/B11)",
          role: "calc",
          style: "pct",
        },
        {
          ref: "F11",
          formula: '=IF(ABS(E11)>$B$3,"Check","OK")',
          role: "calc",
          style: {
            align: "right",
          },
        },
        {
          ref: "A12",
          value: "Training",
          role: "label",
        },
        {
          ref: "B12",
          value: 6000,
          role: "input",
          style: "usd",
        },
        {
          ref: "C12",
          value: 6250,
          role: "input",
          style: "usd",
        },
        {
          ref: "D12",
          formula: "=C12-B12",
          role: "calc",
          style: "usd",
        },
        {
          ref: "E12",
          formula: "=IF(B12=0,0,D12/B12)",
          role: "calc",
          style: "pct",
        },
        {
          ref: "F12",
          formula: '=IF(ABS(E12)>$B$3,"Check","OK")',
          role: "calc",
          style: {
            align: "right",
          },
        },
        {
          ref: "A13",
          value: "Office supplies",
          role: "label",
        },
        {
          ref: "B13",
          value: 3000,
          role: "input",
          style: "usd",
        },
        {
          ref: "C13",
          value: 2100,
          role: "input",
          style: "usd",
        },
        {
          ref: "D13",
          formula: "=C13-B13",
          role: "calc",
          style: "usd",
        },
        {
          ref: "E13",
          formula: "=IF(B13=0,0,D13/B13)",
          role: "calc",
          style: "pct",
        },
        {
          ref: "F13",
          formula: '=IF(ABS(E13)>$B$3,"Check","OK")',
          role: "calc",
          style: {
            align: "right",
          },
        },
        {
          ref: "A14",
          value: "Total",
          role: "label",
          style: {
            bold: true,
          },
        },
        {
          ref: "B14",
          formula: "=SUM(B7:B13)",
          role: "calc",
          style: "total",
        },
        {
          ref: "C14",
          formula: "=SUM(C7:C13)",
          role: "calc",
          style: "total",
        },
        {
          ref: "D14",
          formula: "=C14-B14",
          role: "calc",
          style: "total",
        },
        {
          ref: "E14",
          formula: "=IF(B14=0,0,D14/B14)",
          role: "calc",
          style: "totalPct",
        },
        {
          ref: "F14",
          formula: '=IF(ABS(E14)>$B$3,"Check","OK")',
          role: "calc",
          style: {
            bold: true,
            align: "right",
            border: "top",
          },
        },
      ],
      conditionalFormats: [
        {
          range: "F7:F14",
          rule: {
            type: "cellIs",
            operator: "eq",
            value: "Check",
          },
          style: {
            bold: true,
            fontColor: "B91C1C",
            fill: "FDE2E2",
          },
        },
        {
          range: "D7:D13",
          rule: {
            type: "cellIs",
            operator: "gt",
            value: 0,
          },
          style: {
            fontColor: "B91C1C",
          },
        },
      ],
      charts: [
        {
          type: "bar",
          title: "Budget and actual by cost line",
          anchor: "A17",
          widthCols: 6,
          heightRows: 18,
          categories: "'Q3 2026'!$A$7:$A$13",
          series: [
            {
              name: "Budget",
              values: "'Q3 2026'!$B$7:$B$13",
              color: "9CB3C9",
            },
            {
              name: "Actual",
              values: "'Q3 2026'!$C$7:$C$13",
              color: "1F4E79",
            },
          ],
          yAxis: {
            numFmt: '"$"#,##0',
          },
          legend: "bottom",
        },
      ],
    },
  ],
};

export const meetingMinutes: DocumentSpecInput = {
  lang: "en-GB",
  title: "Management meeting minutes",
  subtitle: "Tuesday 17 November 2026, 09:00 to 10:30, meeting room 2",
  font: "Arial",
  page: {
    size: "A4",
    orientation: "portrait",
  },
  header: "Management meeting · 17 November 2026",
  footer: "Internal",
  blocks: [
    {
      kind: "heading",
      level: 1,
      text: "Attendees",
    },
    {
      kind: "paragraph",
      text: [
        {
          text: "Present: ",
          bold: true,
        },
        "Anna Weber (managing director, chair), Tom Price (finance), Lena Novak (sales), Raj Mehta (operations). ",
        {
          text: "Apologies: ",
          bold: true,
        },
        "Sara Kim (people).",
      ],
    },
    {
      kind: "heading",
      level: 1,
      text: "1. October results",
    },
    {
      kind: "paragraph",
      text: "Tom presented the October figures. Revenue was 4% above plan; costs were on plan. Cash is above the minimum level for the third month in a row.",
    },
    {
      kind: "heading",
      level: 2,
      text: "Decision",
    },
    {
      kind: "paragraph",
      text: "The forecast for the year stays as it is. Tom will review it again in January.",
    },
    {
      kind: "heading",
      level: 1,
      text: "2. Price list for 2027",
    },
    {
      kind: "paragraph",
      text: "Lena proposed a 3% price rise from 1 February 2027. Two large customers have fixed prices until March; they keep their prices until then.",
    },
    {
      kind: "heading",
      level: 2,
      text: "Decision",
    },
    {
      kind: "paragraph",
      text: "Approved. Customers get written notice by 15 December.",
    },
    {
      kind: "heading",
      level: 1,
      text: "3. Warehouse move",
    },
    {
      kind: "paragraph",
      text: "Raj reported that the new warehouse is ready on 8 January. The move takes four days. Deliveries stop for two of them.",
    },
    {
      kind: "list",
      style: "bullet",
      items: [
        "Tell customers about the two days without deliveries",
        "Book extra staff for the move",
        "Check the insurance cover for stock in transit",
      ],
    },
    {
      kind: "heading",
      level: 1,
      text: "Actions",
    },
    {
      kind: "table",
      columns: ["Action", "Owner", "Due"],
      rows: [
        ["Send the price notice to customers", "Lena Novak", "15 Dec 2026"],
        ["Review the year forecast", "Tom Price", "12 Jan 2027"],
        ["Write to customers about the delivery stop", "Raj Mehta", "4 Dec 2026"],
        ["Confirm insurance cover for the move", "Tom Price", "1 Dec 2026"],
        ["Book temporary staff for the move", "Sara Kim", "11 Dec 2026"],
      ],
    },
    {
      kind: "heading",
      level: 1,
      text: "Next meeting",
    },
    {
      kind: "paragraph",
      text: "Tuesday 15 December 2026 at 09:00.",
    },
  ],
};

export const invoiceList = {
  header: ["Invoice", "Customer", "Issue date", "Due date", "Amount", "Currency", "Status"],
  rows: [
    ["INV-2026-0412", "Acme Supplies Ltd", "2026-10-02", "2026-11-01", 1240.5, "USD", "Overdue"],
    ["INV-2026-0418", "Birch & Co", "2026-10-09", "2026-11-08", 830, "USD", "Overdue"],
    ["INV-2026-0425", "Cobalt Engineering", "2026-10-16", "2026-11-15", 4100, "USD", "Overdue"],
    ["INV-2026-0431", "Delta Retail Group", "2026-10-23", "2026-11-22", 2675.25, "USD", "Due today"],
    ["INV-2026-0437", "Evergreen Cafe", "2026-10-30", "2026-11-29", 312.8, "USD", "Open"],
    ["INV-2026-0442", "Fjord Logistics", "2026-11-05", "2026-12-05", 9850, "USD", "Open"],
    ["INV-2026-0447", "Granite Studios", "2026-11-12", "2026-12-12", 1500, "USD", "Open"],
    ["INV-2026-0451", "=Harbor Marine", "2026-11-16", "2026-12-16", 760, "USD", "Open"],
  ],
  bom: true,
};
