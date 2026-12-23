// The words a cell has no room for, set where a search finds them and no
// reader sees them.
import type { Line, PageItem, PageWindow, TextLineItem, TextToken, Token } from '@/layout/page-doc';
import { pt } from '@/core/ir';

/** The size the words are set at where the cell is wide enough for all of them on a line. */
const SIZE_PT = 0.5;

/** The least size they are set at: a writer rounds to a thousandth of a point. */
const LEAST_PT = 0.05;

/** How much of the cell's width they may take. */
const SPREAD = 0.9;

/**
 * The lines a cell has no room for as words nobody sees (ISO 32000-1 §9.3.6,
 * mode 3), so small that all of them stand along the cell's own foot: selected
 * there, or read back from where they stand, they are that cell's and not its
 * neighbour's. Only their text is kept: no rule, colour, link or picture.
 *
 * @param lines    The lines, top to bottom.
 * @param after    The last line the cell does show.
 * @param cell     The cell's box, down from the page's top.
 * @param structId The cell's structure element, in a tagged document.
 * @returns The words, on as few lines as they take.
 */
export function outOfSight(
  lines: ReadonlyArray<Line>,
  after: Line | undefined,
  cell: PageWindow,
  structId?: number,
): Array<PageItem> {
  const words = wordsOf(lines, after);
  const first = lines[0];
  if (!first || !words.some((t) => !t.isSpace)) return [];
  const room = cell.width * SPREAD;
  const perPt = words.reduce((sum, t) => sum + t.widthPt / t.fontSizePt, 0);
  const sizePt = Math.max(LEAST_PT, Math.min(SIZE_PT, room / perPt));
  const rows: Array<Array<TextToken>> = [[]];
  let used = 0;
  for (const word of words) {
    const widthPt = (word.widthPt * sizePt) / word.fontSizePt;
    if (used > 0 && used + widthPt > room + sizePt) {
      rows.push([]);
      used = 0;
    }
    rows[rows.length - 1]!.push(unseen(word, sizePt, widthPt));
    used += widthPt;
  }
  const top = cell.y + Math.max(0, cell.height - (rows.length + 0.5) * sizePt);
  return rows.map((tokens, i): TextLineItem => {
    const contentWidthPt = tokens.reduce((sum, t) => sum + t.widthPt, 0);
    return {
      type: 'line',
      line: {
        tokens,
        contentWidthPt,
        maxFontSizePt: sizePt,
        availableWidthPt: contentWidthPt,
        firstLine: true,
        resolved: { ...first.resolved, alignment: 'left' },
        isLastInParagraph: true,
      },
      originX: pt(cell.x + (cell.width * (1 - SPREAD)) / 2),
      baselineY: pt(top + (i + 1) * sizePt),
      unseen: true,
      ...(structId !== undefined ? { structId } : {}),
    };
  });
}

/**
 * The words of some lines as one row of tokens, a blank between a line and the
 * next, and between the line before them and the first, unless the cell's edge
 * cut a word in two there. The letters of turned text, which a sheet sets one
 * under the other, are words again, a line with none the blank between two.
 */
function wordsOf(lines: ReadonlyArray<Line>, after: Line | undefined): Array<TextToken> {
  const stacked = lines.every((line) => {
    const said = line.tokens.filter(says);
    return said.reduce((n, t) => n + [...t.text].length, 0) <= 1;
  });
  const endsWord = (line: Line | undefined): boolean => {
    if (!line) return true;
    const last = line.tokens.filter(says).pop();
    if (!last || last.isSpace) return true;
    if (stacked) return false;
    return line.isLastInParagraph || !!line.droppedSpaces;
  };
  const out: Array<TextToken> = [];
  let parted = endsWord(after);
  for (const line of lines) {
    const row = line.tokens.filter(says);
    const first = row[0];
    if (first && !first.isSpace && parted && !out.at(-1)?.isSpace) out.push(blankOf(first));
    out.push(...row);
    parted = endsWord(line);
  }
  return out;
}

/** Whether a token has words, or a blank, to be read. */
function says(t: Token): t is TextToken {
  return t.kind === 'text' && t.text !== '' && t.tab !== true;
}

/** A blank in the face of a word beside it, or the room for one where the face has none on the page. */
function blankOf(word: TextToken): TextToken {
  const { font, fontSizePt } = word;
  const gid = font.parsed.glyphForCodepoint(0x20);
  const drawn = gid !== 0 && font.gids.has(gid) && font.boxes !== true;
  return {
    ...word,
    text: drawn ? ' ' : '',
    isSpace: true,
    widthPt: drawn ? font.measure.textWidthPt(' ', fontSizePt) : fontSizePt / 2,
    ...(drawn ? {} : { tab: true }),
  };
}

/** A token's text alone, small and not painted (textAlpha 0). */
function unseen(t: TextToken, fontSizePt: number, widthPt: number): TextToken {
  const { textOutline: _line, letterSpacingPt: _spacing, ...drawn } = t.resolvedRun;
  const { textGradient: _sweep, ...run } = drawn;
  const { shadingColorHex: _ground, highlightColorHex: _marker, ...plain } = run;
  const widthScale = t.synthetic?.widthScale;
  return {
    kind: 'text',
    text: t.text,
    isSpace: t.isSpace,
    font: t.font,
    fontSizePt,
    widthPt,
    bidiLevel: t.bidiLevel,
    resolvedRun: { ...plain, underline: 'none', strike: false, textAlpha: 0 },
    ...(t.tab === true ? { tab: true } : {}),
    ...(widthScale !== undefined ? { synthetic: { widthScale } } : {}),
  };
}
