// Edit existing Office files with a JSON edit plan. Parts the plan does not
// touch are copied byte for byte; only changed parts are compressed again.

export { editWorkbook, outlineWorkbook, type EditWorkbookOptions } from "./xlsx/edit";
export { documentPageBreakCandidates, editDocument, outlineDocument } from "./docx/edit";
export { editDeck, outlineDeck } from "./pptx/edit";
export { deckTextBoxCandidates, type DeckTextBoxCandidate } from "./pptx/position";
export {
  CellStylePatchSchema,
  DeckEditOpSchema,
  DeckEditPlanSchema,
  DocumentEditOpSchema,
  DocumentEditPlanSchema,
  ParagraphAnchorSchema,
  TrackChangesSchema,
  WorkbookEditOpSchema,
  WorkbookEditPlanSchema,
  type DeckEditOp,
  type DeckEditPlan,
  type DeckEditPlanInput,
  type DocumentEditOp,
  type DocumentEditPlan,
  type DocumentEditPlanInput,
  type ParagraphAnchor,
  type WorkbookEditOp,
  type WorkbookEditPlan,
  type WorkbookEditPlanInput,
} from "./plan";
export type { EditFailure, EditOptions, EditResult, EditSuccess } from "./result";
export type { PartChanges } from "./package";
export { EditError } from "./errors";
export { comparePackages, type PackageComparison } from "./compare";
export { rewriteFormula, shiftFormula, renameInFormula, type RowOp } from "./refs";
