export { FORMULA_ERROR_VALUES, scanWorkbook, type FormulaError, type WorkbookScan } from "./formula-errors";
export { recalcWorkbook, renderToPngs, type RecalcResult, type RenderOptions, type RenderResult } from "./render";
export {
  findOfficeTools,
  normalizeLocale,
  OfficeToolsUnavailableError,
  profileXcu,
  requireOfficeTools,
  type OfficeTools,
} from "./tools";
export { parseCellRef, sheetNameProblem, type SemanticIssueCode } from "./semantic";
export {
  validatePackage,
  type OfficeKind,
  type PackageIssue,
  type PackageIssueCode,
  type PackageReport,
} from "./validate";
export {
  bodyGaps,
  CENTRED_SLIDE_KINDS,
  DECK_BODY_BAND_IN,
  deckLayoutScan,
  deckTextBoxes,
  parseBboxHtml,
  pdfWords,
  OFF_CENTRE_MAX_IN,
  offCentreSlides,
  RULE_MIN_CLEARANCE_PT,
  ruleClearance,
  scanDeckLayout,
  type BodyGaps,
  type DeckLayoutScan,
  type OffCentreSlide,
  type PdfPage,
  type PdfWord,
  type TextBox,
} from "./deck-layout";
export {
  scanWorkbookLayout,
  workbookLayoutScan,
  workbookTextCells,
  type WorkbookLayoutScan,
  type WorkbookTextCell,
} from "./workbook-layout";
export {
  FLAT_LINE_FILL,
  PIE_LEGEND_MAX_GAP_IN,
  detachedPieLegends,
  flatLineChart,
  flatLineCharts,
  pieLegendGap,
  type DetachedPieLegend,
  type FlatLineChart,
} from "./chart-scale";
export { EMPTY_BAND_PT, emptyAreaRatio, NEAR_EMPTY_RATIO, nearEmptyPages } from "./page-fill";
export { AVG_CHAR_EM, BOLD_WIDTH, breakLines, charEm, figureWidth, LINE_EM, textWidth, wrappedLines } from "./text-measure";
export { fileOrigin, forOrigin, hostRunner, LAYOUT_ONLY_IDS, mergePreviewFindings, parsePages, previewFile, sniffKind } from "./preview/preview";
export { formatNumber } from "./preview/numfmt";
export { parseDeck, type DeckModel } from "./preview/deck";
export { loadRasteriser, rasteriseSvg, slideSvg, woffToSfnt } from "./preview/draw";
export {
  PREVIEW_DEFAULTS,
  type PreviewFinding,
  type PreviewImage,
  type PreviewImageCoverage,
  type PreviewKind,
  type PreviewLevel,
  type PreviewOptions,
  type PreviewPrintCoverage,
  type PreviewResult,
  type PreviewRunner,
} from "./preview/types";
export { installOfficePreview, OFFICE_PREVIEW_INSTALL_COMMAND, OFFICE_PREVIEW_PACKAGES } from "./preview/install";
export { exportPdf, PdfExportUnavailableError, pageRangeFilter, pdfConvertArg, type ExportPdfOptions, type ExportPdfResult } from "./pdf";
