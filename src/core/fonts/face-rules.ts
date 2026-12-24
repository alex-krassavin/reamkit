/**
 * Where a face says its lines go, in 2048ths of the size: `post` underlinePosition (here
 * down from the baseline) and underlineThickness, `OS/2` yStrikeoutPosition (up from it)
 * and yStrikeoutSize. A cut that is not there has the numbers of the plain one, the bold
 * italic those of the bold.
 *
 * Read from the faces Office for Mac brings and macOS has, for the families that decks and
 * sheets name. A page is often set in a stand-in with numbers of its own: Carlito has its
 * line 103 under the baseline and 194 deep where Calibri has 232 and 134.
 */
const RULES = `
andale mono|205 102 622 102
aptos,aptos display,aptos light,aptos narrow,aptos semibold|100 50 731 102
arial|217 150 530 102|b 217 215 530 102
arial black,bookman old style|256 123 530 102
arial narrow|217 150 530 102|bi 217 215 530 102
arial unicode ms|205 102 632 102
baskerville old face|225 90 450 85
book antiqua|268 119 530 102
calibri|232 134 512 134|b 232 134 512 186
calibri light|261 104 512 134
cambria|125 116 510 102|b 105 156 510 102
cambria math|125 116 510 102
candara|133 20 530 102
century,century schoolbook|205 102 530 102
century gothic|197 119 530 102|b 188 184 530 102
comic sans ms|272 175 630 175
consolas|266 144 512 102|b 217 194 512 194
constantia|154 102 450 100
corbel|190 120 512 102
courier|365 118 0 0|b 295 188 0 0
courier new|477 84 530 102|b 477 205 530 102
franklin gothic book,franklin gothic medium,garamond,gill sans mt,perpetua|154 102 530 102
georgia|181 101 594 101|b 180 122 618 122|i 183 96 589 96|bi 181 120 618 120
gill sans|154 102 530 102|b 154 102 611 102
goudy old style|180 82 550 82|b 180 117 550 117|i 180 71 550 71
helvetica|155 101 512 102
helvetica neue|205 102 512 102
impact|205 102 690 102
lucida console,lucida sans unicode|205 102 579 102
lucida sans|200 100 800 100
malgun gothic|400 119 627 102
meiryo|205 102 760 108|b 205 102 722 184
microsoft yahei|178 129 655 102|b 407 129 655 102
mingliu,pmingliu|220 100 520 102
monaco|77 155 250 50
ms gothic,ms pgothic|136 152 528 104
ms mincho,ms pmincho|192 96 528 104
nsimsun,simsun|176 96 520 96
palatino linotype|208 120 530 120|b 208 120 530 122|bi 256 103 530 120
rockwell|160 102 530 102|b 160 140 530 140|bi 154 102 530 102
tahoma|170 130 689 130|b 144 201 689 201
times|155 101 530 80|b 136 139 530 80
times new roman|223 100 530 102|b 223 195 530 102
trebuchet ms|261 127 530 127|b 261 200 530 200
tw cen mt|152 120 530 120
verdana|180 120 679 120|b 139 211 773 211
yu gothic|205 104 858 94
`;

/** A line of a face: how far its top edge is over the baseline, and how deep it is, in sizes. */
export interface FaceRule {
  readonly over: number;
  readonly depth: number;
}

/** The lines of a face, under its letters and through them. */
export interface FaceRules {
  readonly under: FaceRule;
  /** None for a face that does not say. */
  readonly through?: FaceRule;
}

type Cut = '' | 'b' | 'i' | 'bi';

const FACES: ReadonlyMap<string, ReadonlyMap<Cut, FaceRules>> = new Map(
  RULES.trim()
    .split('\n')
    .flatMap((row) => {
      const [names = '', ...cuts] = row.split('|');
      const rules = new Map(
        cuts.map((said): [Cut, FaceRules] => {
          const [, cut = '', numbers = ''] = /^([bi]*) ?(.*)$/u.exec(said) ?? [];
          const [down = 0, deep = 0, up = 0, thick = 0] = numbers
            .split(' ')
            .map((n) => Number(n) / 2048);
          return [
            cut as Cut,
            {
              under: { over: -down, depth: deep },
              ...(thick > 0 && { through: { over: up, depth: thick } }),
            },
          ];
        }),
      );
      return names.split(',').map((name) => [name, rules] as const);
    }),
);

/**
 * The lines the face of a name has under its letters and through them.
 *
 * @param family The name, in any case.
 * @param bold   Whether its letters are bold.
 * @param italic Whether they are italic.
 * @returns Its lines, or `undefined` for a family not known here.
 */
export function faceRules(family: string, bold = false, italic = false): FaceRules | undefined {
  const cuts = FACES.get(family.trim().toLowerCase());
  if (cuts === undefined) return undefined;
  const own = bold ? (italic && cuts.get('bi')) || cuts.get('b') : italic && cuts.get('i');
  return own || cuts.get('');
}
