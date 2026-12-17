// The fonts a page draws with are gathered from its resources and from those
// of every form it paints (§8.8). A form that states no /Resources of its own
// draws with its parent's (§7.8.3), and a parent's /XObject lists every form
// again — so a walk that only keeps a form off its OWN path reaches each
// dictionary once for every ordering of the forms above it. Two LibreOffice
// PDFs of the corpus (corpus/.lo-cache/3634f07fe93494ef.pdf, 54ef61cc914b0bb0.pdf)
// held parse there for eleven hours.

import { describe, expect, it, vi } from 'vitest';

import type { PdfDict } from '@/pdf/objects';
import { PdfFile } from '@/pdf-reader/document';
import { eachPageFont } from '@/pdf-reader/embedded-fonts';
import { PdfName } from '@/pdf/objects';

/** A PDF of the given object bodies, numbered from 1; object 1 is the catalog. */
function pdfOf(objects: ReadonlyArray<string>): Uint8Array {
  let pdf = '%PDF-1.7\n';
  const offsets: Array<number> = [];
  objects.forEach((body, i) => {
    offsets.push(pdf.length);
    pdf += `${String(i + 1)} 0 obj\n${body}\nendobj\n`;
  });
  const xref = pdf.length;
  pdf += `xref\n0 ${String(objects.length + 1)}\n0000000000 65535 f \n`;
  for (const off of offsets) pdf += `${String(off).padStart(10, '0')} 00000 n \n`;
  pdf += `trailer\n<< /Size ${String(objects.length + 1)} /Root 1 0 R >>\n`;
  pdf += `startxref\n${String(xref)}\n%%EOF\n`;
  return new TextEncoder().encode(pdf);
}

const form = (resources = ''): string =>
  `<< /Type /XObject /Subtype /Form /BBox [0 0 10 10] ${resources} /Length 0 >>\nstream\n\nendstream`;
const font = (name: string): string =>
  `<< /Type /Font /Subtype /TrueType /BaseFont /${name} /Encoding /WinAnsiEncoding >>`;

/** The /BaseFont of every font eachPageFont visits, in order. */
function fontsOf(file: PdfFile): Array<string> {
  const names: Array<string> = [];
  eachPageFont(file, file.pages(), (dict: PdfDict) => {
    const base = file.resolve(dict.get('BaseFont') ?? new PdfName(''));
    if (base instanceof PdfName) names.push(base.value);
  });
  return names;
}

describe('the fonts behind a page’s forms (§8.8)', () => {
  it('walks a resource dictionary once, however many forms inherit it', () => {
    // Seven forms with no /Resources of their own: each draws with the page's,
    // which list all seven again. The walk went through every chain of distinct
    // forms up to eight deep — 13 700 passes here, and past any patience with
    // the dozens of forms a LibreOffice page carries.
    const forms = Array.from({ length: 7 }, (_, i) => `/X${String(i)} ${String(i + 6)} 0 R`).join(
      ' ',
    );
    const file = PdfFile.parse(
      pdfOf([
        '<< /Type /Catalog /Pages 2 0 R >>',
        '<< /Type /Pages /Kids [3 0 R] /Count 1 >>',
        `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Resources << /Font << /F1 5 0 R >> /XObject << ${forms} >> >> /Contents 4 0 R >>`,
        '<< /Length 0 >>\nstream\n\nendstream',
        font('Arial'),
        ...Array.from({ length: 7 }, () => form()),
      ]),
    );
    const get = vi.spyOn(file, 'get');
    expect(fontsOf(file)).toEqual(['Arial']);
    const walks = get.mock.calls.filter(([, key]) => key === 'XObject').length;
    expect(walks).toBeLessThanOrEqual(8);
  });

  it('still finds a font that only a form’s own resources hold', () => {
    const file = PdfFile.parse(
      pdfOf([
        '<< /Type /Catalog /Pages 2 0 R >>',
        '<< /Type /Pages /Kids [3 0 R] /Count 1 >>',
        '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Resources << /XObject << /A 5 0 R /B 6 0 R >> >> /Contents 4 0 R >>',
        '<< /Length 0 >>\nstream\n\nendstream',
        form(), // inherits the page's resources, and so lists A and B again
        form('/Resources << /Font << /F2 7 0 R >> >>'),
        font('Garamond'),
      ]),
    );
    expect(fontsOf(file)).toEqual(['Garamond']);
  });

  it('walks a dictionary again when a shorter way reaches it, so its forms are not cut short', () => {
    // A chain of forms eight deep reaches R first at the depth limit, where its
    // own forms are not entered; the page then reaches R one step down, and
    // the font behind R's form must still be found.
    const chain = Array.from({ length: 8 }, (_, i) => {
      const next = i + 1 < 8 ? `/C ${String(i + 6)} 0 R` : '/R 14 0 R';
      return form(`/Resources << /XObject << ${next} >> >>`);
    });
    const file = PdfFile.parse(
      pdfOf([
        '<< /Type /Catalog /Pages 2 0 R >>',
        '<< /Type /Pages /Kids [3 0 R] /Count 1 >>',
        '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Resources << /XObject << /Chain 5 0 R /Short 14 0 R >> >> /Contents 4 0 R >>',
        '<< /Length 0 >>\nstream\n\nendstream',
        ...chain, // objects 5–12: 5 → 6 → … → 12 → R
        font('Unused'),
        form('/Resources 15 0 R'), // 14: R, the form whose resources are object 15
        '<< /XObject << /Inner 16 0 R >> >>',
        form('/Resources << /Font << /F3 17 0 R >> >>'),
        font('Baskerville'),
      ]),
    );
    expect(fontsOf(file)).toEqual(['Baskerville']);
  });
});
