/**
 * The line Word for Mac sets each face it has at, in 2048ths of the size: the
 * ascent, the gap it adds above it and the descent. A face's line is its
 * `hhea` line (the `OS/2` typo line where the face sets USE_TYPO_METRICS); an
 * East Asian face's is Word's rule for one, 1.3 times its ascent and descent,
 * half the rest above and half below. A face is East Asian where its `OS/2`
 * code pages name a Chinese, Japanese or Korean one, as Brush Script MT's do,
 * or, with no `OS/2` table, where it has Hangul, Han or kana (AppleMyungjo
 * stands at 2146 above and 1014 below, not its `hhea` 1780 and 651).
 *
 * Word sets each cut at its own face's line: a bold Helvetica Neue stands at
 * its bold face's 2056 of 2048 above the baseline, not the regular's 2007, and
 * a cut a family has no face of at the face Word draws it in (a bold italic
 * Didot at Didot Bold's).
 *
 * Measured in Word for Mac on 161 names and on the cuts of 16 families
 * (probes lines1 to lines4, 16.12), and on the cuts of 25 East Asian ones
 * (lines5, lines6, 16.12), each within Word's 1/300-inch grid of the line
 * read here; the rest read by the same rule from Office's faces
 * (`Microsoft Word.app/Contents/Resources/DFonts`, Word's own copy first) and
 * the system's, under every name Word finds a face by (see
 * `word-mac-fonts.ts`). Not listed: faces with no `x`, whose Latin text Word
 * sets in another face (Al Bayan's in Cambria, see `wordLatinFrom`); symbol
 * faces but Bookshelf Symbol 7 and Monotype Sorts (`styled-layout.ts` gives
 * Symbol's, the Wingdings', Webdings', MT Extra's and Marlett's); a face's
 * own name where `styled-layout.ts`'s tables give its family (Word set "Aptos
 * Italic" in Calibri). A family those tables give is here only for a cut it sets at
 * another line (Calisto MT Bold). One cut stands at another face's line, as
 * measured: Word draws a bold Microsoft YaHei in its bold face, whose line is
 * the regular's, and sets it at its Light face's, 2619 above and 923 below.
 */
const LINES = `
abadi mt condensed extra bold|1788 0 568
abadi mt condensed light|1788 0 568
academy engraved let plain:1.0|1400 0 1024
american typewriter|1851 0 512|b 1942 0 569|bi 1942 0 569
american typewriter condensed|1804 0 512
american typewriter condensed light|1688 0 512
american typewriter light|1821 0 512
american typewriter semibold|1851 0 512
andale mono|1858 0 446
angsana new|1927 0 840|b 1974 0 862|i 1927 0 818|bi 2033 0 862
apple chancery|2289 0 952
apple sd gothic neo|2212 0 983
apple sd gothic neo extrabold|2212 0 983
apple sd gothic neo heavy|2212 0 983
apple sd gothic neo light|2212 0 983
apple sd gothic neo medium|2212 0 983
apple sd gothic neo semibold|2212 0 983
apple sd gothic neo thin|2212 0 983
apple sd gothic neo ultralight|2212 0 983
applemyungjo|2146 0 1017
arial rounded mt bold|1938 0 432
avenir|2048 0 750
avenir black|2048 0 750
avenir black oblique|2048 0 750
avenir book|2048 0 750
avenir book oblique|2048 0 750
avenir heavy|2048 0 750
avenir heavy oblique|2048 0 750
avenir light|2048 0 750
avenir light oblique|2048 0 750
avenir medium|2048 0 750
avenir medium oblique|2048 0 750
avenir next|2048 0 750
avenir next condensed|2048 0 750
avenir next condensed demi bold|2048 0 750
avenir next condensed demi bold italic|2048 0 750
avenir next condensed heavy|2048 0 750
avenir next condensed medium|2048 0 750
avenir next condensed ultra light|2048 0 750
avenir next condensed ultra light italic|2048 0 750
avenir next demi bold|2048 0 750
avenir next heavy|2048 0 750
avenir next medium|2048 0 750
avenir next ultra light|2048 0 750
avenir oblique|2048 0 750
ayuthaya|2186 0 657
bangla mn|2156 0 1591
bangla sangam mn|1664 240 768
baskerville|1839 0 504|b 1836 0 522|i 1804 0 504|bi 1802 0 511
baskerville old face|1536 0 512
baskerville semibold|1835 0 506
bauhaus 93|1841 673 477
bell mt|1723 0 554
bernard mt condensed|1986 0 446
big caslon medium|1913 37 526
bodoni 72|1917 0 545|b 1890 0 557|i 1939 0 598|bi 1890 0 557
bodoni 72 book|1917 0 545
bodoni 72 oldstyle|1917 0 545|b 1890 0 557|i 1939 0 598|bi 1890 0 557
bodoni 72 oldstyle book|1917 0 545
bodoni 72 smallcaps book|1917 0 537
bodoni ornaments|1659 0 391
bookshelf symbol 7|1760 0 288
bradley hand|1741 0 817
braggadocio|1587 0 313
britannic bold|1707 0 341
brush script mt|2197 0 1069
brush script mt italic|2197 0 1069
calisto mt|1894 0 470|b 1538 228 653|i 1848 0 512|bi 1894 0 512
chalkboard|2007 27 579
chalkboard se|2317 27 579
chalkboard se light|2317 27 579
chalkduster|2007 27 579
charter|2007 0 492
charter black|2007 0 492
charter roman|2007 0 492
cochin|1837 0 512|b 1872 0 512|i 1815 0 479|bi 1874 0 479
colonna mt|1460 0 705
cooper black|1880 0 469
copperplate|1563 39 508|b 1571 41 508|bi 1571 41 508
copperplate gothic bold|1813 0 465
copperplate light|1556 39 510
cordia new|1829 0 520|b 1706 0 535|bi 1706 0 536
cordiaupc|1829 0 520|b 1706 0 535|bi 1706 0 536
curlz mt|2103 0 614
david|1505 0 510
desdemona|1948 0 400
devanagari sangam mn|1900 280 874
didot|1927 49 612|b 1985 53 602|i 1929 51 594|bi 1985 53 602
din alternate|1921 0 463
din condensed|1458 410 590
dubai|2312 0 1145
dubai light|2312 0 1145
dubai medium|2312 0 1145
edwardian script itc|1742 0 672
engravers mt|1920 0 465
euphemia ucas|2237 84 466
eurostile|1774 154 428|b 1638 0 410|bi 1638 0 410
footlight mt light|1416 0 458
franklin gothic demi cond|1877 0 445
franklin gothic heavy|1877 0 445
franklin gothic medium cond|1877 0 445
futura|2127 61 532|b 2128 61 532|i 2126 60 539|bi 2128 61 532
futura condensed extrabold|2055 56 553
futura condensed medium|2014 60 448
futura medium|2127 61 532
gabriola|1400 1434 648
galvji|1980 0 432
galvji bold oblique|1980 0 432
galvji oblique|1980 0 432
gautami|1892 348 1664
geneva|2048 171 512
gill sans|1880 0 472|b 1890 0 481|i 1862 0 471|bi 1886 0 481
gill sans light|1839 0 488
gill sans mt condensed|1913 0 553
gill sans mt ext condensed bold|2045 0 407
gill sans semibold|1931 0 512
gill sans ultra bold|2036 0 516
gloucester mt extra condensed|1936 0 446
grantha sangam mn|1780 0 1760
gujarati sangam mn|2150 205 717
gurmukhi mn|1946 600 502
gurmukhi sangam mn|2045 0 613
haettenschweiler|1802 137 246
harrington|1936 0 472
heiti sc light|2068 0 594
heiti sc medium|2068 0 594
heiti tc light|2068 0 594
heiti tc medium|2068 0 594
helvetica neue|1950 57 436|b 1997 59 444|i 1960 57 436|bi 1997 59 444
helvetica neue condensed black|1991 57 465
helvetica neue light|1980 59 436
helvetica neue medium|1997 59 444
helvetica neue thin|1980 59 436
helvetica neue ultralight|1907 55 436
herculanum|1628 0 420
hiragino kaku gothic pro w3|2109 0 553
hiragino kaku gothic pro w6|2109 0 553
hiragino kaku gothic pron w3|2109 0 553
hiragino kaku gothic pron w6|2109 0 553
hiragino kaku gothic std w8|2109 0 553
hiragino kaku gothic stdn w8|2109 0 553
hiragino maru gothic pro w4|2109 0 553
hiragino maru gothic pron w4|2109 0 553
hiragino mincho pro w3|2109 0 553
hiragino mincho pro w6|2109 0 553
hiragino mincho pron|2109 0 553
hiragino mincho pron w3|2109 0 553
hiragino mincho pron w6|2109 0 553
hiragino sans|2109 0 553
hiragino sans gb w3|2109 0 553
hiragino sans gb w6|2109 0 553
hiragino sans w0|2109 0 553
hiragino sans w1|2109 0 553
hiragino sans w2|2109 0 553
hiragino sans w3|2109 0 553
hiragino sans w4|2109 0 553
hiragino sans w5|2109 0 553
hiragino sans w6|2109 0 553
hiragino sans w7|2109 0 553
hiragino sans w8|2109 0 553
hiragino sans w9|2109 0 553
hoefler text|1477 0 571
hoefler text black|1477 0 571
imprint mt shadow|1903 0 510
inaimathi|1741 0 819
kannada mn|1825 87 575
kannada sangam mn|1992 695 646
kartika|2013 0 908
kefa iii|2007 0 451
khmer mn|2020 0 1693
khmer sangam mn|2294 380 1393
kino mt|1833 0 486
kohinoor bangla|2150 205 717
kohinoor bangla light|2150 205 717
kohinoor bangla medium|2150 205 717
kohinoor bangla semibold|2150 205 717
kohinoor devanagari|2150 205 717
kohinoor devanagari light|2150 205 717
kohinoor devanagari medium|2150 205 717
kohinoor devanagari semibold|2150 205 717
kohinoor telugu|2150 205 717
kohinoor telugu light|2150 205 717
kohinoor telugu medium|2150 205 717
kohinoor telugu semibold|2150 205 717
krungthep|2070 0 538
lao mn|1825 87 900
lao sangam mn|2052 0 646
latha|2048 0 1352
lucida blackletter|2159 0 445
lucida calligraphy|2122 0 666
lucida fax|1980 0 432
lucida grande|1980 0 432
lucida handwriting|2098 0 727
lucida sans typewriter|1974 0 432
luminari|2013 0 729
malayalam mn|2056 359 502
malayalam sangam mn|1664 240 768
mangal|2542 0 898
marker felt thin|1778 0 446
marker felt wide|1860 0 485
matura mt script capitals|1755 0 970
microsoft himalaya|1212 0 836
microsoft new tai lue|1899 0 780
microsoft sans serif|1888 0 430
microsoft tai le|1899 0 705
microsoft yahei|2572 0 941|b 2619 0 923|bi 2619 0 923
microsoft yi baiti|1760 53 290
mingliu-extb|1948 0 716
mingliu_hkscs-extb|1948 0 716
mistral|1543 0 505
modern no. 20|1620 143 428
monaco|2048 171 512
mongolian baiti|1729 0 449
monotype corsiva|1618 60 620
monotype sorts|1641 0 411
ms reference sans serif|2059 0 430
mukta mahee|2314 0 1090
muktamahee bold|2314 0 1090
muktamahee extrabold|2314 0 1090
muktamahee extralight|2314 0 1090
muktamahee light|2314 0 1090
muktamahee medium|2314 0 1090
muktamahee regular|2314 0 1090
muktamahee semibold|2314 0 1090
myanmar text|2122 0 1689|b 2210 0 1689|bi 2210 0 1689
news gothic mt|2013 0 463
noteworthy|2621 31 655
noteworthy light|2621 31 655
nyala|1660 0 480
onyx|1819 0 372
optima|1882 51 549|b 1886 51 549|i 1890 51 537|bi 1907 51 535
optima extrablack|1968 53 537
oriya mn|1825 87 575
oriya sangam mn|2150 205 716
palatino|1685 0 568
papyrus|1925 0 1235
papyrus condensed|1925 0 1235
party let plain|1365 0 1024
perpetua titling mt|1536 375 512|b 1536 416 512|bi 1536 416 512
perpetua titling mt light|1536 375 512
phosphate inline|1925 102 532
phosphate solid|1925 102 532
plantagenet cherokee|1427 152 584
pmingliu-extb|1948 0 716
pt mono|1812 0 481
pt sans|1843 244 565
pt sans caption|1843 244 565
pt sans narrow|1843 244 565
pt serif|2085 0 565
pt serif caption|2085 0 565
rockwell condensed|1927 0 481
rockwell extra bold|1937 0 468
sathu|1850 0 649
savoye let plain:1.0|1410 0 1024
segoe print|2555 46 1014
segoe script|2230 45 1014
shree devanagari 714|1893 272 875
signpainter-housescript|1434 139 410
signpainter-housescript semibold|1434 139 410
silom|1964 0 647
sinhala mn|1825 0 575
sinhala sangam mn|2102 259 646
skia|1591 0 457
snell roundhand|1919 0 664
snell roundhand black|1919 0 664
songti sc|2601 0 1126
songti sc black|2601 0 1126
songti sc light|2601 0 1126
songti tc|2601 0 1126
songti tc light|2601 0 1126
stencil|1490 0 558
stix two text|1561 512 487
stsong|2068 0 594
sukhumvit set|2259 20 971
sukhumvit set light|2259 20 971
sukhumvit set medium|2259 20 971
sukhumvit set text|2259 20 971
sukhumvit set thin|2259 20 971
tamil mn|1825 87 575
tamil sangam mn|1550 -210 717
telugu mn|1825 87 575
telugu sangam mn|2021 28 1270
th sarabunpsk|1741 0 942
trattatello|2355 0 1356
tunga|2048 224 1352
tw cen mt condensed|1694 0 494
tw cen mt condensed extra bold|1788 0 430
wide latin|1616 0 432
zapfino|3840 0 3077
`;

type FaceLine = readonly [number, number, number];

interface FaceLines {
  readonly regular: FaceLine;
  readonly bold?: FaceLine;
  readonly italic?: FaceLine;
  readonly boldItalic?: FaceLine;
}

const CUTS = { b: 'bold', i: 'italic', bi: 'boldItalic' } as const;

const WORD_FACE_LINES: ReadonlyMap<string, FaceLines> = (() => {
  const triple = (text: string): FaceLine => {
    const [ascent, gap, descent] = text.split(' ').map(Number);
    return [ascent!, gap!, descent!];
  };
  const lines = new Map<string, FaceLines>();
  for (const row of LINES.trim().split('\n')) {
    const [name, regular, ...cuts] = row.split('|');
    const entry: { -readonly [K in keyof FaceLines]: FaceLines[K] } = { regular: triple(regular!) };
    for (const cut of cuts) {
      const at = cut.indexOf(' ');
      entry[CUTS[cut.slice(0, at) as keyof typeof CUTS]] = triple(cut.slice(at + 1));
    }
    lines.set(name!, entry);
  }
  return lines;
})();

/**
 * The line Word sets a face of its own at, by the name a run gives it and the
 * cut it asks for (see {@link LINES}).
 *
 * @param name   The family or face name, lower case and trimmed.
 * @param bold   Whether the run is bold.
 * @param italic Whether the run is italic.
 * @returns The ascent, gap and descent in 2048ths of the size, or `undefined`
 *   when Word has no such face here.
 */
export function wordFaceLine(name: string, bold = false, italic = false): FaceLine | undefined {
  const lines = WORD_FACE_LINES.get(name);
  if (lines === undefined) return undefined;
  return wordFaceCutLine(name, bold, italic) ?? lines.regular;
}

/**
 * The line of a cut Word sets at another line than its family's regular face:
 * its bold, italic or bold italic face's (see {@link LINES}).
 *
 * @param name   The family or face name, lower case and trimmed.
 * @param bold   Whether the run is bold.
 * @param italic Whether the run is italic.
 * @returns The ascent, gap and descent in 2048ths of the size, or `undefined`
 *   when the cut stands at the family's regular line (or Word has no such face).
 */
export function wordFaceCutLine(
  name: string,
  bold: boolean,
  italic: boolean,
): FaceLine | undefined {
  const lines = WORD_FACE_LINES.get(name);
  if (lines === undefined) return undefined;
  if (bold && italic) return lines.boldItalic;
  if (bold) return lines.bold;
  return italic ? lines.italic : undefined;
}
