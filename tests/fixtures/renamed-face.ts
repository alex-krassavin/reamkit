/**
 * A font file under another name of as many letters: what the layout takes for the face of that
 * name, with the glyphs of this one.
 *
 * @param bytes The font file.
 * @param from  The name it has.
 * @param to    The name it gets, of the same length.
 * @returns A copy whose names say `to`.
 */
export function renamedFace(bytes: Uint8Array, from: string, to: string): Uint8Array {
  if (from.length !== to.length) throw new Error('names of different length');
  const copy = Uint8Array.from(bytes);
  // One byte a letter in a Macintosh record of the name table, two in a Windows one.
  for (const step of [1, 2])
    for (let at = 0; at + from.length * step <= copy.length; at++) {
      const here = [...from].every(
        (c, i) =>
          copy[at + i * step + step - 1] === c.charCodeAt(0) &&
          (step === 1 || copy[at + i * step] === 0),
      );
      if (here) [...to].forEach((c, i) => (copy[at + i * step + step - 1] = c.charCodeAt(0)));
    }
  return copy;
}
