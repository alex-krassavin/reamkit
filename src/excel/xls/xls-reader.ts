// Legacy `.xls` reader (XLS-3) — the DocumentReader that sniffs a BIFF8 binary
// workbook (an OLE2/CFB container holding a `Workbook` stream) and reads it into
// the same SheetDoc the OOXML xlsx reader produces, so the whole render pipeline
// (projection → PDF/SVG/HTML, and even re-write to .xlsx) works on a 1997–2003
// `.xls`. What of a workbook is not read is told of where it has any.

import type { DocumentReader } from '@/core/ir/adapters';
import type { Loss } from '@/core/ir';
import type { SheetDoc } from '@/core/ir/sheet';

import { FEATURES } from '@/core/ir';
import { isCfb, openCfb } from '@/core/ole/cfb';
import { readXlsToSheetDoc } from '@/excel/xls/biff-reader';

// A `.xls` is an OLE2 container with a `Workbook` (BIFF8) or `Book` (BIFF5)
// stream. The check also keeps a `.doc`/`.ppt` (or an encrypted OOXML, which is
// also a CFB but holds `EncryptedPackage`) from mis-routing here.
function looksLikeXls(bytes: Uint8Array): boolean {
  if (!isCfb(bytes)) return false;
  try {
    const cfb = openCfb(bytes);
    return cfb.hasStream('Workbook') || cfb.hasStream('Book');
  } catch {
    return false;
  }
}

/**
 * The legacy `.xls` {@link DocumentReader} (XLS-3): sniffs a BIFF8 OLE2/CFB
 * workbook and reads it into the same {@link SheetDoc} the OOXML xlsx reader
 * produces, so the whole render pipeline works on a 1997–2003 `.xls`. Reports what
 * of a sheet does not come through: a table's style, an autofilter's criteria, a rule
 * or a drawing that cannot be read.
 */
export const xlsReader: DocumentReader<SheetDoc> = {
  id: 'xls',
  produces: 'sheet',
  supports: new Set([FEATURES.text, FEATURES.tables]),
  sniff: looksLikeXls,
  read: (bytes) => {
    const losses: Array<Loss> = [];
    return { doc: readXlsToSheetDoc(bytes, (loss) => losses.push(loss)), losses };
  },
};
