export { NumberingState, formatLevelMarker, startsAgain } from '@/core/numbering/state';
export { formatCounter } from '@/core/numbering/formats';
export {
  applyNumbering,
  applyNumberingToHeadersFooters,
  applyNumberingToNotes,
  noteReferenceOrder,
  wordBandOrder,
} from '@/core/numbering/apply';
export {
  NoteCount,
  WORD_NOTE_FORMATS,
  noteFormatsOf,
  noteNumberingsOf,
  substituteNoteNumber,
} from '@/core/numbering/notes';
export type {
  NoteFormats,
  NoteKind,
  NoteLabels,
  NoteNumbering,
  NoteNumberings,
} from '@/core/numbering/notes';
