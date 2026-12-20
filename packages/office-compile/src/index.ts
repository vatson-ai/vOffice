// Deterministic compilers from office-spec specs to Office files.

export { chartTitlePt, compileWorkbook, totalLabel, type CompileWorkbookOptions } from "./xlsx/compile";
export { DIGITAL_SOURCE_TYPE, finishMetadata, provenanceProperties, type Provenance, type ProvenanceOptions } from "./metadata";
export { copyCachedValues, writeCachedValues, type Cached } from "./xlsx/cached-values";
export { fillChartCaches } from "./xlsx/chart-caches";
export { chartCachedSeries, emptyChartFindings, reviewChartData } from "./xlsx/chart-data";
export { evaluateWorkbookSpec, type EvaluatedWorkbook, type EvaluateOptions } from "./xlsx/evaluate";
export {
  buildWorkbook,
  formatFormulaErrors,
  type BuildWorkbookOptions,
  type BuildWorkbookResult,
  type BuiltWorkbook,
  type WorkbookFormulaErrors,
  type WorkbookSpecRejected,
} from "./xlsx/build";
export { axisFormats, balanceLists, barAxisMin, centreOffset, columnDecimals, compileDeck, type ListLayout, type CompileDeckOptions, type CompiledDeck, lineAxisMin, looksLikeShares, tableColumns, timelineLineY, timelineTitlePt } from "./pptx/compile";
export { roundChartBox } from "./pptx/round-chart";
export { buildDeck, type BuildDeckOptions, type BuildDeckResult, type BuiltDeck, type DeckSpecRejected } from "./pptx/build";
export { compileDocument, figureLabel, isClauseHeading, percentWidths, tocTitle, type CompileDocumentOptions, type CompiledDocument } from "./docx/compile";
export { deckTheme, type DeckThemeParts } from "./pptx/post-pass";
export { displaySize, MAX_IMAGE_BYTES, svgSize } from "./docx/media";
export {
  diffInline,
  diffWords,
  markChanges,
  redlineRunsXml,
  redlineSpec,
  tokenize,
  type DiffOp,
  type DiffPart,
  type MarkChangesResult,
  type RedlineOptions,
  type RedlineSpecResult,
  type RedlineStats,
  type RedlineXmlOptions,
} from "./docx/redline";
export {
  buildDocument,
  type BuildDocumentOptions,
  type BuildDocumentResult,
  type BuiltDocument,
  type DocumentSpecRejected,
} from "./docx/build";
export { csvText, writeCsv, type CsvCell, type CsvOptions } from "./csv/write";
export { containBox, imageSize, type ImageResolver, type ResolvedImage } from "./pptx/image";
export { contrastRatio, figureWidth, fitText, textWidth, wrappedLines } from "./pptx/layout";
export {
  deckTexts,
  findingsFromIssues,
  formatFindings,
  reviewDeckSpec,
  type ReviewDeckOptions,
  ruleForIssue,
  styleFindings,
  type FindingSource,
  type ReviewFinding,
} from "./review/deck-review";
export {
  diffDeckSpecs,
  lookAndFixDeck,
  scoreFindings,
  styleFixCounts,
  type DeckReviseInput,
  type DeckReviser,
  type DeckVisionInput,
  type DeckVisionReviewer,
  type LookAndFixDeckOptions,
  type LookAndFixDeckResult,
  type LookAndFixRound,
  type StyleFixRule,
} from "./review/look-and-fix";
export type { ReviseInput, VisionFinding } from "./review/look-and-fix";
export {
  findingsFromFormulaErrors,
  findingsFromWorkbookIssues,
  hardCodedLiterals,
  locateCell,
  reviewWorkbookSpec,
  ruleForWorkbookIssue,
  workbookTexts,
} from "./review/workbook-review";
export {
  diffWorkbookSpecs,
  lookAndFixWorkbook,
  type LookAndFixWorkbookOptions,
  type LookAndFixWorkbookResult,
  type WorkbookReviseInput,
  type WorkbookReviser,
  type WorkbookVisionInput,
  type WorkbookVisionReviewer,
} from "./review/workbook-look-and-fix";
export {
  applyDocxTemplate,
  applyPptxTemplate,
  applyXlsxTemplate,
  deckThemeFromTemplate,
  pickLayout,
  workbookFontFromTemplate,
  type TemplateNote,
} from "./template";
