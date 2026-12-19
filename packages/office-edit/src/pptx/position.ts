import { EditError } from "../errors";
import { OfficePackage } from "../package";
import { q } from "../result";
import { applySplices, attr, type XmlNode, path, startTag, withAttr } from "../xml";
import { Deck, type Shape, type SlideInfo } from "./deck";

const EMU_PER_POINT = 12_700;
const EDGE_TOLERANCE = 2 * EMU_PER_POINT;
const EDGE_INSET = 18 * EMU_PER_POINT;
const MAX_CANDIDATES = 8;

type BoxFit = { shape: Shape; id: number; offset: XmlNode; x: number; y: number };

function fitBox(xml: string, shape: Shape, { cx, cy }: ReturnType<Deck["size"]>, leftGuide: number): BoxFit | undefined {
  if (shape.node.parent?.local !== "spTree" || shape.ph || !shape.text.trim()) return;
  const props = path(shape.node, "nvSpPr", "cNvPr");
  const xfrm = path(shape.node, "spPr", "xfrm");
  const offset = xfrm && path(xfrm, "off");
  const size = xfrm && path(xfrm, "ext");
  if (!props || !xfrm || !offset || !size || Number(attr(xml, xfrm, "rot") ?? 0) !== 0) return;
  const id = Number(attr(xml, props, "id"));
  const x = Number(attr(xml, offset, "x"));
  const y = Number(attr(xml, offset, "y"));
  const w = Number(attr(xml, size, "cx"));
  const h = Number(attr(xml, size, "cy"));
  if (![id, x, y, w, h, cx, cy].every(Number.isSafeInteger) || id < 1 || w <= 0 || h <= 0 || w > cx || h > cy) return;
  if (x + w <= 0 || y + h <= 0 || x >= cx || y >= cy) return;
  if (x >= -EDGE_TOLERANCE && y >= -EDGE_TOLERANCE && x + w <= cx + EDGE_TOLERANCE && y + h <= cy + EDGE_TOLERANCE) return;
  const fitAxis = (start: number, room: number) => {
    const inset = Math.min(EDGE_INSET, Math.floor(room / 2));
    return start < 0 ? inset : start > room ? room - inset : start;
  };
  const xInside = x < 0 && leftGuide > 0 && leftGuide <= Math.min(cx - w, cx * 0.1) ? leftGuide : fitAxis(x, cx - w);
  return { shape, id, offset, x: xInside, y: fitAxis(y, cy - h) };
}

function slideFits(deck: Deck, slide: SlideInfo): { xml: string; fits: BoxFit[] } {
  const { xml, shapes } = deck.shapes(slide.part);
  const size = deck.size();
  const title = shapes.find(({ ph, node }) => ph === "title" && node.parent?.local === "spTree");
  const titleOffset = title && path(title.node, "spPr", "xfrm", "off");
  const leftGuide = titleOffset ? Number(attr(xml, titleOffset, "x")) : 0;
  const fits = shapes.flatMap((shape) => {
    const fit = fitBox(xml, shape, size, leftGuide);
    return fit ? [fit] : [];
  });
  return { xml, fits };
}

export interface DeckTextBoxCandidate {
  slide: number;
  shapeId: number;
  text: string;
}

export function deckTextBoxCandidates(bytes: Uint8Array, slides: readonly number[]): { candidates: DeckTextBoxCandidate[]; omitted: number } {
  const deck = new Deck(new OfficePackage(bytes));
  const wanted = new Set(slides);
  const candidates: DeckTextBoxCandidate[] = [];
  let omitted = 0;
  for (const slide of deck.slides()) {
    if (!wanted.has(slide.number)) continue;
    for (const { id, shape } of slideFits(deck, slide).fits) {
      if (candidates.length === MAX_CANDIDATES) {
        omitted++;
        continue;
      }
      candidates.push({ slide: slide.number, shapeId: id, text: q(shape.text) });
    }
  }
  return { candidates, omitted };
}

export function fitTextBox(deck: Deck, slide: SlideInfo, shapeId: number): string {
  const { xml, fits } = slideFits(deck, slide);
  const matches = fits.filter(({ id }) => id === shapeId);
  if (matches.length !== 1) {
    throw new EditError(`Slide ${slide.number} needs one partially off-slide, unrotated text box with shape ID ${shapeId} that fits at its current size`,
      fits.slice(0, MAX_CANDIDATES).map(({ id, shape }) => `shape ${id}: ${q(shape.text)}`));
  }
  const { offset, x, y, shape } = matches[0]!;
  const tag = withAttr(withAttr(startTag(xml, offset), "x", String(x)), "y", String(y));
  deck.pkg.write(slide.part, applySplices(xml, [{ start: offset.start, end: offset.openEnd, text: tag }]));
  return `slide ${slide.number}, shape ${shapeId} ${q(shape.text)}: moved inside the slide`;
}
