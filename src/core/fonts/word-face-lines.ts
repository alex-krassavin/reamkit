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
 * faces but Bookshelf Symbol 7 and Monotype Sorts ({@link WORD_LINE_METRICS} gives
 * Symbol's, the Wingdings', Webdings', MT Extra's and Marlett's); a face's
 * own name where that table or `styled-layout.ts`'s gives its family (Word set "Aptos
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
helvetica neue condensed bold|1968 57 453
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

/**
 * The line Word for Mac sets a face without Latin letters at (see
 * `wordLatinFrom`), by the name a run gives it, one value a name: the line of
 * its script and of the characters below U+0250 it keeps (Geeza Pro's full
 * stop, Al Bayan's `!`), whichever face draws them, Ream's stand-in or its
 * fallback, whose line is not the face's: Ream stood Al Bayan's Arabic on
 * Noto Sans Arabic's line, 76.03 pt apart at 36 pt, where Word sets it at Al
 * Bayan's 2031 over 1041, 54.00 pt apart. Word draws some of these names'
 * script in another face, on that face's line: Noto Sans Armenian's
 * in Sylfaen, Al Nile's, Damascus' and Noto Sans Adlam's in Times New Roman,
 * Noto Sans Bamum's in Ebrima, Noto Sans Cham's and the STIX faces' in
 * Cambria, and Noto Sans Cham's `!` too.
 *
 * Measured on our probes nolines1 (the script) and nolines2 (a character each
 * keeps), 16.12: per name, rows of three of its characters at 36 pt between
 * Calibri rows; the line is the step within the face, the part above the
 * baseline the steps into and out of it, each within Word's 1/300-inch grid,
 * 14 of 2048 at 36 pt. The two agree for 66 of the 67 names with both; Noto
 * Sans Mongolian's `·` Word draws in Calibri. Diwan Thuluth's, Farisi's and
 * Waseem's lines are nolines2's alone; Apple Color Emoji's is
 * `styled-layout.ts`'s.
 */
const NO_LATIN_LINES = `
al bayan|2031 0 1041
al nile|1915 0 447
al tarikh|1130 0 918
apple braille|1779 0 515
arial hebrew|1499 0 686
arial hebrew scholar|1492 0 693
baghdad|1881 0 918
beirut|1567 0 563
corsiva hebrew|1280 0 631
damascus|1912 0 443
decotype naskh|2407 0 1307
devanagari mt|1895 0 1395
diwan kufi|2850 0 1000
diwan thuluth|2072 0 1437
farisi|2270 0 2003
geeza pro|2096 0 689
gujarati mt|1861 0 1293
gurmukhi mt|1765 0 911
itf devanagari|2345 0 727
itf devanagari marathi|2349 0 723
kailasa|1731 0 918
kohinoor gujarati|2154 0 918
kokonor|2175 0 1266
kufistandardgk|1929 0 966
mishafi gold|1611 0 1358
mshtakan|1915 0 447
muna|1512 0 686
nadeem|1874 0 939
new peninim mt|1492 0 597
noto nastaliq urdu|3905 0 1222
noto sans adlam|1915 0 447
noto sans armenian|2120 0 570
noto sans armenian blk|2120 0 570
noto sans armenian extbd|2127 0 576
noto sans armenian extlt|2110 0 580
noto sans armenian light|2120 0 570
noto sans armenian med|2120 0 570
noto sans armenian sembd|2127 0 576
noto sans armenian thin|2120 0 583
noto sans avestan|2164 0 621
noto sans bamum|2256 0 529
noto sans bassa vah|2175 0 610
noto sans batak|2181 0 604
noto sans bhaiksuki|1970 0 938
noto sans buginese|2164 0 621
noto sans buhid|2181 0 604
noto sans carian|2188 0 611
noto sans caucalban|1997 0 556
noto sans caucasian albanian|1997 0 556
noto sans chakma|2328 0 662
noto sans cham|1949 0 454
noto sans coptic|2175 0 610
noto sans cuneiform|3253 0 1416
noto sans cypriot|2198 0 607
noto sans duployan|2188 0 611
noto sans egypthiero|2707 0 665
noto sans egyptian hieroglyphs|2202 0 515
noto sans elbasan|1738 0 542
noto sans glagolitic|2198 0 607
noto sans gothic|2188 0 611
noto sans gunjala gondi|2072 0 522
noto sans hanifi rohingya|1915 0 447
noto sans hanifirohg|1915 0 447
noto sans hanunoo|2185 0 607
noto sans hatran|2188 0 611
noto sans imparamaic|2175 0 610
noto sans imperial aramaic|1949 0 454
noto sans inscriptional pahlavi|1942 0 461
noto sans inscriptional parthian|1953 0 450
noto sans inspahlavi|2181 0 727
noto sans insparthi|2181 0 618
noto sans javanese|2291 0 1873
noto sans kaithi|2202 0 870
noto sans kannada|1632 0 1126
noto sans kannada black|1642 0 1116
noto sans kannada extrabold|1649 0 1109
noto sans kannada extralight|1656 0 1116
noto sans kannada light|1656 0 1116
noto sans kannada medium|1632 0 1126
noto sans kannada semibold|1642 0 1116
noto sans kannada thin|1649 0 1109
noto sans kayah li|1949 0 454
noto sans kharoshthi|2188 0 625
noto sans khojki|2861 0 935
noto sans khudawadi|1929 0 774
noto sans lepcha|2195 0 918
noto sans limbu|2175 0 610
noto sans linear a|2185 0 600
noto sans linear b|2175 0 610
noto sans lisu|2202 0 529
noto sans lycian|2175 0 610
noto sans lydian|2181 0 604
noto sans mahajani|1557 0 491
noto sans mandaic|1485 0 863
noto sans manichaean|1615 0 706
noto sans marchen|2270 0 1102
noto sans masaram gondi|2045 0 413
noto sans meetei mayek|1949 0 454
noto sans mende kikakui|2096 0 498
noto sans meroitic|1901 0 857
noto sans miao|2332 0 726
noto sans modi|1826 0 946
noto sans mongolian|2990 0 587
noto sans mro|2175 0 610
noto sans multani|2181 0 604
noto sans myanmar|2714 0 1764
noto sans myanmar blk|2703 0 1775
noto sans myanmar extbd|2707 0 1758
noto sans myanmar extlt|2714 0 1764
noto sans myanmar light|2707 0 1771
noto sans myanmar med|2697 0 1768
noto sans myanmar sembd|2714 0 1764
noto sans myanmar thin|2707 0 1771
noto sans nabataean|2185 0 600
noto sans nag mundari|1949 0 454
noto sans new tai lue|1895 0 781
noto sans newa|2127 0 808
noto sans nko|2175 0 610
noto sans ol chiki|2198 0 533
noto sans old hungarian|1765 0 365
noto sans old italic|2175 0 610
noto sans old north arabian|2181 0 604
noto sans old permic|2188 0 611
noto sans old persian|2212 0 505
noto sans old south arabian|1949 0 454
noto sans old turkic|2175 0 610
noto sans oldhung|1758 0 358
noto sans oldnorarab|2188 0 597
noto sans oldsouarab|2188 0 611
noto sans oriya|1878 0 989
noto sans osage|2188 0 611
noto sans osmanya|2175 0 610
noto sans pahawh hmong|2181 0 604
noto sans palmyrene|2188 0 611
noto sans pau cin hau|1946 0 457
noto sans phagspa|2181 0 604
noto sans phoenician|2188 0 597
noto sans psalter pahlavi|1915 0 447
noto sans psapahlavi|1512 0 1137
noto sans rejang|2164 0 621
noto sans samaritan|2181 0 604
noto sans saurashtra|2188 0 611
noto sans sharada|1895 0 931
noto sans siddham|2048 0 2103
noto sans sora sompeng|2202 0 515
noto sans sorasomp|2202 0 515
noto sans sundanese|1949 0 454
noto sans sunuwar|2175 0 610
noto sans syloti nagri|2185 0 600
noto sans syriac|1895 0 1000
noto sans tagalog|2181 0 604
noto sans tagbanwa|2188 0 597
noto sans tai le|2188 0 611
noto sans tai tham|1953 0 450
noto sans tai viet|2175 0 610
noto sans takri|1949 0 631
noto sans thaana|2332 0 972
noto sans tifinagh|2175 0 610
noto sans tirhuta|2089 0 1071
noto sans ugaritic|1519 0 788
noto sans vai|2175 0 610
noto sans wancho|2243 0 337
noto sans warang citi|1949 0 454
noto sans yi|2185 0 607
noto sans zawgyi|2120 0 1703
noto sans zawgyi blk|2113 0 1696
noto sans zawgyi extbd|2113 0 1696
noto sans zawgyi extlt|2116 0 1700
noto sans zawgyi light|2113 0 1696
noto sans zawgyi med|2120 0 1689
noto sans zawgyi sembd|2113 0 1696
noto sans zawgyi thin|2116 0 1700
noto serif ahom|1997 0 1389
noto serif balinese|2181 0 1492
noto serif hmong nyiakeng|1949 0 454
noto serif myanmar|2540 0 2587
noto serif myanmar blk|2536 0 2584
noto serif myanmar extbd|2530 0 2576
noto serif myanmar extlt|2540 0 2587
noto serif myanmar light|2536 0 2584
noto serif myanmar med|2530 0 2576
noto serif myanmar sembd|2540 0 2587
noto serif myanmar thin|2536 0 2584
noto serif yezidi|1942 0 447
raanana|1465 0 583
sana|1526 0 522
stixintegralsd|1946 0 457
stixintegralssm|1949 0 454
stixintegralsup|1942 0 461
stixintegralsupd|1949 0 454
stixintegralsupsm|1949 0 454
stixnonunicode|1953 0 457
stixsizefivesym|1949 0 454
stixsizefoursym|1942 0 447
stixsizeonesym|1949 0 454
stixsizethreesym|1949 0 454
stixsizetwosym|1953 0 450
stixvariants|1949 0 454
waseem|1820 0 1143
`;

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
  for (const row of NO_LATIN_LINES.trim().split('\n')) {
    const [name, regular] = row.split('|');
    lines.set(name!, { regular: triple(regular!) });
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

/**
 * The single line Word sets a family at, in 2048ths of the size: the ascent,
 * the gap it adds above it, and the descent. It is the face's `hhea` line (the
 * `OS/2` typo line where the face sets USE_TYPO_METRICS), not the `usWin` cell
 * — Book Antiqua stands 1.206 of its size in Word, its cell is 1.243. Measured
 * in Word for Mac on the families marked `*`; the rest read by the same rule
 * from the faces Office ships. The layout draws most of them with a twin or a
 * fallback whose own line differs (Caladea stands 1.15 of its size, Cambria
 * 1.172), so a run's height comes from here, by the family it names, and the
 * face in hand answers only for a family not listed.
 */
export const WORD_LINE_METRICS: ReadonlyMap<string, readonly [number, number, number]> = (() => {
  const arial = [1854, 67, 434] as const;
  const times = [1825, 87, 443] as const;
  const courier = [1705, 0, 615] as const;
  const aptos = [1923, 0, 577] as const;
  const franklin = [1877, 0, 445] as const;
  const century = [2019, 0, 443] as const;
  const lucida = [1980, 0, 432] as const;
  return new Map<string, readonly [number, number, number]>([
    ['calibri', [1950, 0, 550]], // *
    ['calibri light', [1950, 0, 550]], // *
    ['carlito', [1950, 0, 550]],
    ['cambria', [1946, 0, 455]], // *
    ['cambria math', [1946, 0, 455]], // *
    ['apple color emoji', [2048, 0, 640]], // *
    ['menlo', [1901, 0, 483]], // * the system's
    ['apple symbols', [1365, 171, 512]], // * the system's
    ['stix two math', [1561, 512, 487]], // * the system's, its typo line
    ['segoe ui symbol', [2210, 0, 514]], // *
    ['segoe ui historic', [2210, 0, 514]], // *
    ['segoe ui', [2210, 0, 514]], // * Word's own (probe fallline1, 17.12)
    ['arial', arial], // *
    ['helvetica', arial],
    ['liberation sans', arial],
    ['arimo', arial],
    ['arial narrow', [1916, 0, 434]], // *
    ['arial black', [2254, 0, 634]],
    ['times new roman', times], // *
    ['times', times],
    ['liberation serif', times],
    ['tinos', times],
    ['courier new', courier], // *
    ['courier', courier],
    ['liberation mono', courier],
    ['cousine', courier],
    ['aptos', aptos], // *
    ['aptos narrow', aptos],
    ['aptos light', aptos],
    ['aptos semibold', aptos],
    ['aptos extrabold', aptos],
    ['aptos black', aptos],
    ['georgia', [1878, 0, 449]], // *
    ['verdana', [2059, 0, 430]], // *
    ['tahoma', [2049, 0, 423]], // *
    ['trebuchet ms', [1923, 0, 455]], // *
    ['candara', [1484, 452, 564]], // *
    ['consolas', [1521, 350, 527]], // *
    ['constantia', [1538, 452, 510]],
    ['corbel', [1523, 425, 525]],
    ['century gothic', [2060, 0, 451]], // *
    ['century', century],
    ['century schoolbook', century],
    ['garamond', [1765, 0, 539]], // *
    ['book antiqua', [1891, 0, 578]], // *
    ['palatino linotype', [2150, 0, 613]],
    ['bookman old style', [1929, 0, 475]], // *
    ['rockwell', [1937, 0, 468]], // *
    ['franklin gothic book', franklin],
    ['franklin gothic medium', franklin],
    ['franklin gothic demi', franklin],
    ['gill sans mt', [1903, 0, 472]],
    ['tw cen mt', [1753, 0, 477]],
    ['lucida sans unicode', [2246, 0, 901]], // *
    ['lucida sans', lucida],
    ['lucida bright', lucida],
    ['lucida console', [1616, 0, 432]],
    ['comic sans ms', [2257, 0, 597]],
    ['impact', [2066, 0, 432]],
    ['goudy old style', [1832, 140, 486]],
    ['calisto mt', [1894, 0, 470]],
    ['perpetua', [1679, 0, 668]],
    ['symbol', [2059, 0, 450]], // *
    ['wingdings', [1841, 0, 432]],
    ['wingdings 2', [1727, 0, 432]],
    ['wingdings 3', [1900, 0, 432]],
    ['webdings', [1638, 0, 410]],
    // Measured at 9 to 72 pt beside Arial (our probe symline2, 16.12):
    // MT Extra at 0.8 of an em above and 0.5 below, no line of its tables
    // (hhea 1839, 168 and 641; typo 1835, 168 and 410); Marlett at its hhea
    // line, nothing below.
    ['mt extra', [1638, 0, 1024]], // *
    ['marlett', [1920, 0, 0]], // *
  ]);
})();

/**
 * How high Word sets a single line of a family, by the name a run gives it and
 * the cut it asks for.
 *
 * @param family The family or face name, in any case.
 * @param bold   Whether the run is bold.
 * @param italic Whether the run is italic.
 * @returns The part above the baseline and the one below, in shares of the
 *   size, or `undefined` where Word's line of that family is not known.
 */
export function wordLineOf(
  family: string,
  bold = false,
  italic = false,
): { readonly above: number; readonly below: number } | undefined {
  const line = wordLineParts(family, bold, italic);
  return line && { above: (line[0] + line[1]) / 2048, below: line[2] / 2048 };
}

/**
 * {@link wordLineOf} in its parts: the ascent, the gap above it and the descent, in
 * 2048ths of the size.
 */
export function wordLineParts(
  family: string,
  bold = false,
  italic = false,
): readonly [number, number, number] | undefined {
  const name = family.trim().toLowerCase();
  return wordFaceCutLine(name, bold, italic) ?? WORD_LINE_METRICS.get(name) ?? wordFaceLine(name);
}
