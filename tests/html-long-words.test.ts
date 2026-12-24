// A word wider than its line goes on in the next one in HTML, as on the page (CSS Text 3 §5.5
// `overflow-wrap`). It ran out of the page. A word a hair wider stays whole, as does one in a cell.

import { describe, expect, it } from 'vitest';
import { buildDocxFromBody } from './fixtures/build-docx';
import { Ream } from '@/core/converter/ream';

const WHOLE = 'overflow-wrap:normal';

/** The first section's lines are 468 pt wide. */
const htmlOf = async (text: string, properties = ''): Promise<string> => {
  const look = '<w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="24"/>';
  const run = `<w:r><w:rPr>${look}</w:rPr><w:t xml:space="preserve">${text}</w:t></w:r>`;
  const section =
    '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:left="1440" w:right="1440" w:top="1440" w:bottom="1440"/></w:sectPr>';
  const body = `<w:p><w:pPr>${properties}</w:pPr>${run}</w:p>${section}`;
  return new TextDecoder().decode(await Ream.parse(buildDocxFromBody(body)).convert('html'));
};

const paragraphOf = (html: string): string => /<p[^>]*>/u.exec(html)?.[0] ?? '';

describe('long words in HTML', () => {
  it('lets a word much wider than its line go on in the next', async () => {
    const html = await htmlOf('_'.repeat(200));
    expect(html).toMatch(/body\{[^}]*overflow-wrap:break-word/u);
    expect(html).toMatch(/td,th\{[^}]*overflow-wrap:normal/u);
    expect(paragraphOf(html)).not.toContain('overflow-wrap');
  });

  it('keeps one whole that is told to be a hair wider', async () => {
    // An underscore of Arial is 0.556 of its size wide: 6.67 pt here, and 70 fill the line.
    expect(paragraphOf(await htmlOf('_'.repeat(72)))).toContain(WHOLE);
    expect(paragraphOf(await htmlOf('_'.repeat(60)))).not.toContain(WHOLE);
    expect(paragraphOf(await htmlOf('_'.repeat(90)))).not.toContain(WHOLE);
  });

  it('counts the word, not the line', async () => {
    expect(paragraphOf(await htmlOf(`${'_'.repeat(36)} ${'_'.repeat(36)}`))).not.toContain(WHOLE);
    expect(paragraphOf(await htmlOf(`${'_'.repeat(36)}-${'_'.repeat(36)}`))).not.toContain(WHOLE);
  });

  it('keeps words whole where the indents leave no room for them', async () => {
    expect(paragraphOf(await htmlOf('right', '<w:ind w:firstLine="9400"/>'))).toContain(WHOLE);
    expect(paragraphOf(await htmlOf('right', '<w:ind w:left="6000"/>'))).toContain(WHOLE);
  });
});
