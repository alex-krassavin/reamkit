import { describe, expect, it } from 'vitest';

import { buildDocxFromBody } from './fixtures/build-docx';
import { Ream } from '@/core/converter/ream';

const htmlOf = async (body: string): Promise<string> =>
  new TextDecoder().decode(await Ream.parse(buildDocxFromBody(body)).convert('html'));

/** What the page's own style sheet says of a tag, its rules put together. */
function ruleFor(html: string, tag: string): string {
  const sheet = /<style>(.*?)<\/style>/su.exec(html)![1]!;
  return [...sheet.matchAll(/([^{}]+)\{([^{}]*)\}/gu)]
    .filter((m) => m[1]!.split(',').some((s) => s.trim() === tag))
    .map((m) => m[2]!)
    .join(';');
}

describe("a browser's own style sheet has no part in a document's looks", () => {
  it('a heading is as large and as bold as its letters say', async () => {
    const html = await htmlOf(
      '<w:p><w:pPr><w:outlineLvl w:val="0"/></w:pPr><w:r><w:t>Light</w:t></w:r></w:p>' +
        '<w:p><w:pPr><w:outlineLvl w:val="1"/></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>Bold</w:t></w:r></w:p>',
    );
    expect(/<h1[^>]*><span([^>]*)>Light/u.exec(html)![1]).not.toContain('font-weight');
    expect(/<h2[^>]*><span([^>]*)>Bold/u.exec(html)![1]).toContain('font-weight:700');
    for (const tag of ['h1', 'h2', 'h3', 'h4', 'h5', 'h6']) {
      expect(ruleFor(html, tag), tag).toContain('font-size:inherit;font-weight:inherit');
    }
  });

  it('a cell of a heading row is bold where its letters are', async () => {
    const html = await htmlOf(
      '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:trPr><w:tblHeader/></w:trPr>' +
        '<w:tc><w:p><w:r><w:t>Head</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p/>',
    );
    expect(/<th[^>]*>\s*<p[^>]*><span([^>]*)>Head/u.exec(html)![1]).not.toContain('font-weight');
    expect(ruleFor(html, 'th')).toContain('font-weight:inherit');
  });
});
