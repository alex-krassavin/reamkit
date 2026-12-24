import type { Paragraph, RunProperties, ShapeTextBody } from '@/core/document-model';
import { pt } from '@/core/ir';

const UNSIZED_PT = 11;

/**
 * The text of a shape in other sizes. Its fit flag stays: whoever sets the text in them
 * measures it again, as it may no longer wrap.
 *
 * @param text  The text.
 * @param sized The size in points that a run of this size has now.
 */
export function textBodySized(
  text: ShapeTextBody,
  sized: (sizePt: number) => number,
): ShapeTextBody {
  const resized = <TProperties extends RunProperties>(own: TProperties): TProperties => {
    const { fontSizeDefault: _default, ...stated } = own;
    return { ...stated, fontSizePt: pt(sized(own.fontSizePt ?? UNSIZED_PT)) } as TProperties;
  };
  // The paragraph's mark is sized with its runs: an empty paragraph is as tall as its
  // mark, and left at full size the blank lines between a slide's bullets took the room
  // the shrink was making, so the words went on shrinking under them.
  const withMark = (properties: Paragraph['properties']): Paragraph['properties'] => {
    const mark = properties.runProperties;
    if (mark?.fontSizePt === undefined) return properties;
    return { ...properties, runProperties: resized(mark) };
  };
  const content = text.content.map((el) => {
    if (el.kind !== 'paragraph') return el;
    const runs = el.paragraph.runs.map((run) => ({ ...run, properties: resized(run.properties) }));
    const properties = withMark(el.paragraph.properties);
    return { ...el, paragraph: { ...el.paragraph, properties, runs } };
  });
  return { ...text, content };
}
