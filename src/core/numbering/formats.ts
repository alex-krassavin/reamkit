// A list counter in the numerals of its number format, as Word prints it.
//
// ECMA-376 Part 1 §17.18.59 `ST_NumberFormat` names the formats; what each one
// prints is Word's, read back from Word for Mac on probe lists of every format
// (`list string` of each item, the counters 0–40 and starts up to 32767). Word
// keeps quirks of its own there that this follows: the letter formats repeat a
// letter (27 is AA, 28 is BB) and run out of repeats at thirty, the alphabetic
// numerals of Arabic, Hebrew and Hindi wrap at a period of their own, some
// formats print 0 as a digit where others print nothing, and the counting
// systems drop or keep their 一 and their zeros each its own way.

import type { NumberingFormat } from '@/core/document-model';
import { primaryLanguage, spelledNumber } from '@/core/numbering/spelling';

/**
 * A counter in the numerals a §17.18.59 format names, as Word prints it:
 * `lowerRoman` 4 is "iv", `upperLetter` 28 is "BB", `chineseCountingThousand`
 * 101 is "一百〇一". Where a format has no numeral for the number Word prints
 * one space (a letter or a Roman numeral for zero) or nothing (a Hebrew
 * letter for zero, `japaneseDigitalTenThousand` from ten thousand), and so
 * does this.
 *
 * @param format The number format.
 * @param n      The counter's value.
 * @param lang   The language the marker is set in (a BCP 47 tag such as
 *               `"ru-RU"`). Word writes `ordinal`, `cardinalText` and
 *               `ordinalText` in it: this follows Word's `ordinal` suffix in
 *               English, French, German, Dutch, Swedish, Spanish, Portuguese,
 *               Italian, Polish, Turkish and Russian, and spells the numbers
 *               out in English, German, Russian, French, Spanish, Italian,
 *               Portuguese, Polish, Ukrainian, Dutch, Turkish and Swedish — in
 *               English for any other language, as Word itself does for many
 *               (Kazakh, Japanese, Chinese).
 * @returns The counter as that format writes it.
 */
export function formatCounter(format: NumberingFormat, n: number, lang?: string): string {
  if (n < 0 || !Number.isFinite(n)) return '';
  switch (format) {
    // A list never spells money: Word numbers bahtText and dollarText in digits.
    case 'decimal':
    case 'decimalHalfWidth':
    case 'bahtText':
    case 'dollarText':
      return String(n);
    case 'decimalZero':
      return padded(n, 2);
    case 'decimalZero3':
      return padded(n, 3);
    case 'decimalZero4':
      return padded(n, 4);
    case 'decimalZero5':
      return padded(n, 5);
    case 'decimalFullWidth':
    case 'decimalFullWidth2':
      return digitByDigit(n, FULL_WIDTH_DIGITS);
    case 'hindiNumbers':
      return digitByDigit(n, DEVANAGARI_DIGITS);
    case 'thaiNumbers':
      return digitByDigit(n, THAI_DIGITS);
    case 'numberInDash':
      return `- ${String(n)} -`;
    case 'hex':
      return n.toString(16).toUpperCase();
    case 'ordinal':
      return ordinalNumber(n, lang);
    case 'cardinalText':
      return spelledNumber(n, false, lang);
    case 'ordinalText':
      return spelledNumber(n, true, lang);

    // The alphabets and the Roman and Greek numerals have no zero, and Word
    // prints one space for it: "(%1)" at 0 is "( )". The marks and the Hebrew
    // and Arabic letters below print nothing: "()".
    case 'upperLetter':
      return repeated(LATIN_UPPER, n) || ' ';
    case 'lowerLetter':
      return repeated(LATIN_LOWER, n) || ' ';
    case 'russianUpper':
      return repeated(RUSSIAN_UPPER, n) || ' ';
    case 'russianLower':
      return repeated(RUSSIAN_LOWER, n) || ' ';
    case 'bulgarianUpper':
      return repeated(BULGARIAN_UPPER, n) || ' ';
    case 'bulgarianLower':
      return repeated(BULGARIAN_LOWER, n) || ' ';
    case 'turkishUpper':
      return repeated(TURKISH_UPPER, n) || ' ';
    case 'turkishLower':
      return repeated(TURKISH_LOWER, n) || ' ';
    case 'thaiLetters':
      return repeated(THAI_LETTERS, n) || ' ';
    // §17.18.59 `chicago` — the reference marks, doubled each time the four of
    // them run out: * † ‡ § ** †† ‡‡ §§ ***, thirty of a mark at most.
    case 'chicago':
      return repeated(CHICAGO_MARKS, n);
    // Word sets a zero-width non-joiner after each Arabic letter, or before it
    // in the abjad order, so that no two of them join; the count runs in a
    // period of 392.
    case 'arabicAlpha':
      return repeated(ARABIC_ALPHA, n, 392);
    case 'arabicAbjad':
      return repeated(ARABIC_ABJAD, n, 392);
    // Word's two Hindi alphabets are the other way round from their names:
    // `hindiVowels` prints the consonants क ख ग…, `hindiConsonants` the vowels
    // अ आ इ…. Both run in a period of 304.
    case 'hindiVowels':
      return repeated(DEVANAGARI_CONSONANTS, n, 304) || ' ';
    case 'hindiConsonants':
      return repeated(DEVANAGARI_VOWELS, n, 304) || ' ';

    case 'lowerRoman':
      return n === 0 ? ' ' : toRoman(n).toLowerCase();
    case 'upperRoman':
      return n === 0 ? ' ' : toRoman(n);
    case 'greekLower':
      return greekNumeral(n, GREEK_LOWER) || ' ';
    case 'greekUpper':
      return greekNumeral(n, GREEK_UPPER) || ' ';
    case 'hebrew1':
      return n === 0 ? '' : hebrewNumeral(cycled(n, 392));
    case 'hebrew2':
      return n === 0 ? '' : RLM + hebrewLetters(cycled(n, 392));

    // The cycles Word starts again at their end; it prints 0 as a digit.
    case 'aiueo':
      return cycle(AIUEO_HALF, n);
    case 'aiueoFullWidth':
      return cycle(AIUEO_FULL, n);
    case 'iroha':
      return cycle(IROHA_HALF, n);
    case 'irohaFullWidth':
      return cycle(IROHA_FULL, n);
    case 'ganada':
      return cycle(GANADA, n);
    case 'chosung':
      return cycle(CHOSUNG, n);
    case 'ideographZodiacTraditional':
      // The sixty-year cycle: a stem and a branch, both running on.
      return n === 0
        ? '0'
        : HEAVENLY_STEMS[(n - 1) % HEAVENLY_STEMS.length]! +
            EARTHLY_BRANCHES[(n - 1) % EARTHLY_BRANCHES.length]!;

    // The sets that run out, after which Word prints the number in digits.
    case 'decimalEnclosedCircle':
      return n >= 1 && n <= 20 ? String.fromCodePoint(0x2460 + n - 1) : String(n);
    case 'decimalEnclosedFullstop':
      return n >= 1 && n <= 20 ? String.fromCodePoint(0x2488 + n - 1) : String(n);
    case 'decimalEnclosedParen':
      return n >= 1 && n <= 20 ? String.fromCodePoint(0x2474 + n - 1) : String(n);
    case 'decimalEnclosedCircleChinese':
      return n >= 1 && n <= 10 ? String.fromCodePoint(0x2460 + n - 1) : String(n);
    case 'ideographEnclosedCircle':
      return n >= 1 && n <= 10 ? String.fromCodePoint(0x3220 + n - 1) : String(n);
    case 'ideographTraditional':
      return n >= 1 && n <= HEAVENLY_STEMS.length ? HEAVENLY_STEMS[n - 1]! : String(n);
    case 'ideographZodiac':
      return n >= 1 && n <= EARTHLY_BRANCHES.length ? EARTHLY_BRANCHES[n - 1]! : String(n);

    // Digit by digit.
    case 'ideographDigital':
      return digitByDigit(n, IDEOGRAPH_DIGITS);
    case 'japaneseDigitalTenThousand':
      // Word prints nothing from ten thousand on.
      return n >= 10_000 ? '' : digitByDigit(n, IDEOGRAPH_DIGITS);
    case 'taiwaneseDigital':
      return digitByDigit(n, CIRCLE_ZERO_DIGITS);
    case 'koreanDigital2':
      // Zero on its own is the compatibility ideograph U+F9B2, in a number the
      // unified 零 — both as Word writes them.
      return n === 0 ? '\uF9B2' : digitByDigit(n, LING_DIGITS);
    case 'koreanDigital':
      return digitByDigit(n, HANGUL_DIGITS);

    // The counting systems: digits with place units (十百千万).
    case 'chineseCounting':
    case 'taiwaneseCounting':
      // Counted below a hundred, digit by digit from there: 九十九, 一○○.
      return n < 100 ? counted(n, CHINESE_COUNTING) : digitByDigit(n, CIRCLE_ZERO_DIGITS);
    case 'chineseCountingThousand':
      return counted(n, CHINESE_COUNTING_THOUSAND);
    case 'taiwaneseCountingThousand':
      return counted(n, TAIWANESE_COUNTING_THOUSAND);
    case 'ideographLegalTraditional':
      return counted(n, LEGAL_TRADITIONAL);
    case 'chineseLegalSimplified':
      return counted(n, LEGAL_SIMPLIFIED);
    case 'japaneseCounting':
      return counted(n, JAPANESE_COUNTING);
    case 'japaneseLegal':
      return counted(n, JAPANESE_LEGAL);
    case 'koreanCounting':
      return counted(n, KOREAN_COUNTING);
    case 'koreanLegal':
      // The native numbers up to ninety-nine, the Sino-Korean ones from there.
      if (n === 0) return '0';
      return n < 100
        ? KOREAN_NATIVE_TENS[Math.floor(n / 10)]! + KOREAN_NATIVE_ONES[n % 10]!
        : counted(n, KOREAN_COUNTING);

    case 'vietnameseCounting':
      return n === 0 ? 'không' : vietnamese(cycled(n, 1000));
    case 'hindiCounting':
      return n === 0 ? HINDI_0_99[0]! : hindi(cycled(n, 9999));
    case 'thaiCounting':
      return thai(n);

    case 'bullet':
    case 'none':
    default:
      return '';
  }
}

// ---------------------------------------------------------------------------
// Repeats, cycles and periods

/** `n` brought into 1…`period`: Word starts some formats again past a count. */
function cycled(n: number, period: number): number {
  return ((n - 1) % period) + 1;
}

/**
 * A letter for each step through the alphabet, repeated once more each time
 * the alphabet runs out — 27 is AA, 28 is BB — and, as Word does, thirty times
 * at most: Word goes back to a single letter after the thirtieth round. A
 * `period` starts the whole count again past it.
 */
function repeated(letters: ReadonlyArray<string>, n: number, period?: number): string {
  if (n < 1) return '';
  const m = period ? cycled(n, period) : n;
  const round = Math.floor((m - 1) / letters.length) % 30;
  return letters[(m - 1) % letters.length]!.repeat(round + 1);
}

/** A set Word starts again at its end; zero prints as the digit. */
function cycle(set: ReadonlyArray<string>, n: number): string {
  return n === 0 ? '0' : set[(n - 1) % set.length]!;
}

function padded(n: number, width: number): string {
  return String(n).padStart(width, '0');
}

/** Each decimal digit as its own glyph — no units, no elision (10 → 一〇). */
function digitByDigit(n: number, digits: ReadonlyArray<string>): string {
  return String(n)
    .split('')
    .map((d) => digits[Number(d)] ?? d)
    .join('');
}

// ---------------------------------------------------------------------------
// Alphabets

const LATIN_UPPER = Array.from({ length: 26 }, (_, i) => String.fromCharCode(0x41 + i));
const LATIN_LOWER = LATIN_UPPER.map((c) => c.toLowerCase());
// Word's Russian alphabet leaves out ё, й, ъ and ь.
const RUSSIAN_LOWER = [...'абвгдежзиклмнопрстуфхцчшщыэюя'];
const RUSSIAN_UPPER = RUSSIAN_LOWER.map((c) => c.toUpperCase());
// Bulgarian: й and ъ, no ы, э or ь.
const BULGARIAN_LOWER = [...'абвгдежзийклмнопрстуфхцчшщъюя'];
const BULGARIAN_UPPER = BULGARIAN_LOWER.map((c) => c.toUpperCase());
// Turkish, with its dotless ı and dotted İ: no q, w or x.
const TURKISH_LOWER = [...'abcçdefgğhıijklmnoöprsştuüvyz'];
const TURKISH_UPPER = [...'ABCÇDEFGĞHIİJKLMNOÖPRSŞTUÜVYZ'];
// Thai consonants without the obsolete ฃ and ฅ.
const THAI_LETTERS = [...'กขคงจฉชซฌญฎฏฐฑฒณดตถทธนบปผฝพฟภมยรลวศษสหฬอฮ'];
const DEVANAGARI_CONSONANTS = [...'कखगघङचछजझञटठडढणतथदधनऩपफबभमयरऱलळऴवशषसह'];
const DEVANAGARI_VOWELS = [
  ...'अआइईउऊऋऌऍऎएऐऑऒओऔ',
  'अं', // अं
  'अः', // अः
];
const ZWNJ = String.fromCharCode(0x200c);
const ARABIC_ALPHA = [...'أبتثجحخدذرزسشصضطظعغفقكلمنهوي'].map((c) => c + ZWNJ);
const ARABIC_ABJAD = [...'أبجدهوزحطيكلمنسعفصقرشتثخذضظغ'].map((c) => ZWNJ + c);
const CHICAGO_MARKS = ['*', '†', '‡', '§'] as const;

// The cycles of Japanese and Korean kana and jamo, in Word's order. Iroha has
// no half-width ヰ or ヱ, so Word sets the full-width ones among the others,
// and it ends on ン: forty-eight.
const AIUEO_HALF = [...'ｱｲｳｴｵｶｷｸｹｺｻｼｽｾｿﾀﾁﾂﾃﾄﾅﾆﾇﾈﾉﾊﾋﾌﾍﾎﾏﾐﾑﾒﾓﾔﾕﾖﾗﾘﾙﾚﾛﾜｦﾝ'];
const AIUEO_FULL = [
  ...'アイウエオカキクケコサシスセソタチツテトナニヌネノハヒフヘホマミムメモヤユヨラリルレロワヲン',
];
const IROHA_HALF = [...'ｲﾛﾊﾆﾎﾍﾄﾁﾘﾇﾙｦﾜｶﾖﾀﾚｿﾂﾈﾅﾗﾑｳヰﾉｵｸﾔﾏｹﾌｺｴﾃｱｻｷﾕﾒﾐｼヱﾋﾓｾｽﾝ'];
const IROHA_FULL = [
  ...'イロハニホヘトチリヌルヲワカヨタレソツネナラムウヰノオクヤマケフコエテアサキユメミシヱヒモセスン',
];
const GANADA = [...'가나다라마바사아자차카타파하'];
const CHOSUNG = [...'ㄱㄴㄷㄹㅁㅂㅅㅇㅈㅊㅋㅌㅍㅎ'];

// §17.18.59 ideograph cycles. Word's eleventh branch is 戍, not 戌.
const HEAVENLY_STEMS = [...'甲乙丙丁戊己庚辛壬癸'];
const EARTHLY_BRANCHES = [...'子丑寅卯辰巳午未申酉戍亥'];

const FULL_WIDTH_DIGITS = [...'０１２３４５６７８９'];
const DEVANAGARI_DIGITS = [...'०१२३४५६७८९'];
const THAI_DIGITS = [...'๐๑๒๓๔๕๖๗๘๙'];
// The zeros differ: 〇 (U+3007), ○ (U+25CB), 零 and 영.
const IDEOGRAPH_DIGITS = [...'〇一二三四五六七八九'];
const CIRCLE_ZERO_DIGITS = [...'○一二三四五六七八九'];
const LING_DIGITS = [...'零一二三四五六七八九'];
const HANGUL_DIGITS = [...'영일이삼사오육칠팔구'];

// ---------------------------------------------------------------------------
// Roman, Greek and Hebrew numerals

function toRoman(n: number): string {
  const map: ReadonlyArray<readonly [number, string]> = [
    [1000, 'M'],
    [900, 'CM'],
    [500, 'D'],
    [400, 'CD'],
    [100, 'C'],
    [90, 'XC'],
    [50, 'L'],
    [40, 'XL'],
    [10, 'X'],
    [9, 'IX'],
    [5, 'V'],
    [4, 'IV'],
    [1, 'I'],
  ];
  let s = '';
  let v = n;
  for (const [value, ch] of map) {
    while (v >= value) {
      s += ch;
      v -= value;
    }
  }
  return s;
}

interface GreekDigits {
  readonly ones: ReadonlyArray<string>;
  readonly tens: ReadonlyArray<string>;
  readonly hundreds: ReadonlyArray<string>;
}
// Word's Greek numerals (its "α, β, γ, ..." format): 6 is στ, 90 koppa ϟ, 900
// sampi ϡ, and the thousands take a comma before their letter: 1234 is ,ασλδ.
const GREEK_LOWER: GreekDigits = {
  ones: ['', 'α', 'β', 'γ', 'δ', 'ε', 'στ', 'ζ', 'η', 'θ'],
  tens: ['', 'ι', 'κ', 'λ', 'μ', 'ν', 'ξ', 'ο', 'π', 'ϟ'],
  hundreds: ['', 'ρ', 'σ', 'τ', 'υ', 'φ', 'χ', 'ψ', 'ω', 'ϡ'],
};
const GREEK_UPPER: GreekDigits = {
  ones: ['', 'Α', 'Β', 'Γ', 'Δ', 'Ε', 'ΣΤ', 'Ζ', 'Η', 'Θ'],
  tens: ['', 'Ι', 'Κ', 'Λ', 'Μ', 'Ν', 'Ξ', 'Ο', 'Π', 'Ϟ'],
  hundreds: ['', 'Ρ', 'Σ', 'Τ', 'Υ', 'Φ', 'Χ', 'Ψ', 'Ω', 'Ϡ'],
};

/** Greek alphabetic numerals, in a period of 9999 as Word counts them. */
function greekNumeral(n: number, g: GreekDigits): string {
  if (n === 0) return '';
  const m = cycled(n, 9999);
  const thousands = Math.floor(m / 1000);
  return (
    (thousands > 0 ? `,${g.ones[thousands]!}` : '') +
    g.hundreds[Math.floor(m / 100) % 10]! +
    g.tens[Math.floor(m / 10) % 10]! +
    g.ones[m % 10]!
  );
}

// §17.18.59 `hebrew1` — the gematria numerals. 15 and 16 are written טו and טז
// rather than spelling out the divine name; Word counts in a period of 392,
// so the hundreds never pass ש.
const HEBREW_ONES = ['', 'א', 'ב', 'ג', 'ד', 'ה', 'ו', 'ז', 'ח', 'ט'] as const;
const HEBREW_TENS = ['', 'י', 'כ', 'ל', 'מ', 'נ', 'ס', 'ע', 'פ', 'צ'] as const;
const HEBREW_HUNDREDS = ['', 'ק', 'ר', 'ש'] as const;
const HEBREW_ALPHABET = [...'אבגדהוזחטיכלמנסעפצקרשת'];
const RLM = String.fromCharCode(0x200f);

function hebrewNumeral(m: number): string {
  // Word and LibreOffice both print the bare letters in a list marker — the
  // geresh and gershayim a Hebrew numeral carries in running text are not part
  // of the number here.
  const rest = m % 100;
  const tensOnes =
    rest === 15
      ? 'טו'
      : rest === 16
        ? 'טז'
        : HEBREW_TENS[Math.floor(rest / 10)]! + HEBREW_ONES[rest % 10]!;
  return HEBREW_HUNDREDS[Math.floor(m / 100)]! + tensOnes;
}

/**
 * §17.18.59 `hebrew2` — the alphabet as a sequence, which Word carries on past
 * ת by adding a ת for each round: 23 is תא, 45 תתא. Word sets a RIGHT-TO-LEFT
 * MARK before it.
 */
function hebrewLetters(m: number): string {
  return (
    'ת'.repeat(Math.floor((m - 1) / HEBREW_ALPHABET.length)) +
    HEBREW_ALPHABET[(m - 1) % HEBREW_ALPHABET.length]!
  );
}

// ---------------------------------------------------------------------------
// CJK counting

interface CountingSystem {
  /** The digits 1–9 at index 1–9, and at 0 the zero a gap is filled with. */
  readonly digits: ReadonlyArray<string>;
  /** The ten, hundred and thousand. */
  readonly units: readonly [string, string, string];
  /** The ten thousand. */
  readonly myriad: string;
  /** What 0 itself is written as. */
  readonly zero: string;
  /** A run of zeros between two digits is read as one zero (一百〇一). */
  readonly fillsGaps: boolean;
  /**
   * Which 一 before a unit goes unsaid: none; only a leading ten's (十一, but
   * 一百一十); every one before 十百千 (百十一) but not 万's; or every one.
   */
  readonly elides: 'none' | 'leadingTen' | 'belowMyriad' | 'all';
}

const CHINESE_COUNTING: CountingSystem = {
  digits: CIRCLE_ZERO_DIGITS,
  units: ['十', '百', '千'],
  myriad: '万',
  zero: '○',
  fillsGaps: true,
  elides: 'leadingTen',
};
const CHINESE_COUNTING_THOUSAND: CountingSystem = {
  digits: IDEOGRAPH_DIGITS,
  units: ['十', '百', '千'],
  myriad: '万',
  zero: '〇',
  fillsGaps: true,
  elides: 'leadingTen',
};
const TAIWANESE_COUNTING_THOUSAND: CountingSystem = {
  digits: LING_DIGITS,
  units: ['十', '百', '千'],
  myriad: '萬',
  zero: '零',
  fillsGaps: true,
  elides: 'leadingTen',
};
// The formal numerals keep every 一: ten is 壹拾, not 拾.
const LEGAL_TRADITIONAL: CountingSystem = {
  digits: [...'零壹貳參肆伍陸柒捌玖'],
  units: ['拾', '佰', '仟'],
  myriad: '萬',
  zero: '零',
  fillsGaps: true,
  elides: 'none',
};
const LEGAL_SIMPLIFIED: CountingSystem = {
  digits: [...'零壹贰叁肆伍陆柒捌玖'],
  units: ['拾', '佰', '仟'],
  myriad: '萬',
  zero: '零',
  fillsGaps: true,
  elides: 'none',
};
const JAPANESE_COUNTING: CountingSystem = {
  digits: IDEOGRAPH_DIGITS,
  units: ['十', '百', '千'],
  myriad: '万',
  zero: '〇',
  fillsGaps: false,
  elides: 'belowMyriad',
};
const JAPANESE_LEGAL: CountingSystem = {
  digits: [...'〇壱弐参四伍六七八九'],
  units: ['拾', '百', '阡'],
  myriad: '萬',
  zero: '〇',
  fillsGaps: false,
  elides: 'none',
};
const KOREAN_COUNTING: CountingSystem = {
  digits: HANGUL_DIGITS,
  units: ['십', '백', '천'],
  myriad: '만',
  zero: '영',
  fillsGaps: false,
  elides: 'all',
};
const KOREAN_NATIVE_ONES = ['', '하나', '둘', '셋', '넷', '다섯', '여섯', '일곱', '여덟', '아홉'];
const KOREAN_NATIVE_TENS = ['', '열', '스물', '서른', '마흔', '쉰', '예순', '일흔', '여든', '아흔'];

/** A number in a CJK counting system, in groups of ten thousand. */
function counted(n: number, sys: CountingSystem): string {
  if (n === 0) return sys.zero;
  const groups: Array<number> = [];
  for (let v = n; v > 0; v = Math.floor(v / 10_000)) groups.unshift(v % 10_000);
  let out = '';
  groups.forEach((g, i) => {
    const last = i === groups.length - 1;
    if (g === 0) return;
    // A group under a thousand after a higher one has a gap before it.
    if (i > 0 && sys.fillsGaps && g < 1000) out += sys.digits[0]!;
    const myriads = groups.length - 1 - i;
    // Only one myriad (万) is named; past it the digits stand for themselves.
    const unit = myriads === 0 ? '' : sys.myriad.repeat(myriads);
    const word = countGroup(g, sys, i === 0);
    out += (!last && g === 1 && sys.elides === 'all' ? '' : word) + unit;
  });
  return out;
}

/** One group of up to four digits: 二千〇二十六. */
function countGroup(g: number, sys: CountingSystem, leading: boolean): string {
  const ds = [Math.floor(g / 1000), Math.floor(g / 100) % 10, Math.floor(g / 10) % 10, g % 10];
  let out = '';
  let started = false;
  let gap = false;
  ds.forEach((d, k) => {
    const place = 3 - k;
    if (d === 0) {
      if (started) gap = true;
      return;
    }
    if (gap && sys.fillsGaps) out += sys.digits[0]!;
    gap = false;
    if (place === 0) {
      out += sys.digits[d]!;
    } else {
      const elided =
        d === 1 &&
        (sys.elides === 'belowMyriad' ||
          sys.elides === 'all' ||
          (sys.elides === 'leadingTen' && place === 1 && leading && !started));
      out += (elided ? '' : sys.digits[d]!) + sys.units[place - 1]!;
    }
    started = true;
  });
  return out;
}

// ---------------------------------------------------------------------------
// Spelled-out numbers

/**
 * §17.18.59 `ordinal` — the number with the language's ordinal mark, as Word
 * writes it: 1st, 1er, 1., 1:a, 1º, 1°, 1-й. A language without one of its own
 * here (Ukrainian too, in Word) takes the English suffix.
 */
function ordinalNumber(n: number, lang: string | undefined): string {
  const num = String(n);
  const two = n % 100;
  switch (primaryLanguage(lang)) {
    case 'ru':
      return `${num}-й`;
    case 'de':
    case 'pl':
    case 'tr':
      return `${num}.`;
    case 'fr':
      return n === 0 ? num : n === 1 ? `${num}er` : `${num}e`;
    case 'nl':
      return `${num}e`;
    case 'sv':
      return (n % 10 === 1 || n % 10 === 2) && two !== 11 && two !== 12 ? `${num}:a` : `${num}:e`;
    case 'es':
    case 'pt':
      return `${num}\u00BA`;
    case 'it':
      return `${num}\u00B0`;
    default: {
      const suffix = two >= 11 && two <= 13 ? 'th' : (['th', 'st', 'nd', 'rd'][n % 10] ?? 'th');
      return `${num}${suffix}`;
    }
  }
}

// Word writes Vietnamese as the legacy code page 1258 does: the vowel letters
// ă â ê ô ơ ư precomposed, the tone marks as combining characters after them.
const VI_ONES = [
  'không',
  'mô\u0323t',
  'hai',
  'ba',
  'bô\u0301n',
  'năm',
  'sa\u0301u',
  'ba\u0309y',
  'ta\u0301m',
  'chi\u0301n',
];

/**
 * Vietnamese counting, which Word keeps to 1…1000 and starts again past it:
 * mười lăm, hai mươi mốt, một trăm lẻ một, một ngàn.
 */
function vietnamese(m: number): string {
  if (m === 1000) return `${VI_ONES[1]!} nga\u0300n`;
  const below100 = (x: number): string => {
    if (x < 10) return VI_ONES[x]!;
    const t = Math.floor(x / 10);
    const u = x % 10;
    const unit =
      u === 0 ? '' : u === 5 ? ' lăm' : u === 1 && t > 1 ? ' mô\u0301t' : ` ${VI_ONES[u]!}`;
    return (t === 1 ? 'mươ\u0300i' : `${VI_ONES[t]!} mươi`) + unit;
  };
  const h = Math.floor(m / 100);
  const r = m % 100;
  if (h === 0) return below100(r);
  const head = `${VI_ONES[h]!} trăm`;
  if (r === 0) return head;
  return r < 10 ? `${head} le\u0309 ${VI_ONES[r]!}` : `${head} ${below100(r)}`;
}

// Hindi has a word of its own for each number below a hundred. Word spells
// ड़ as ड + nukta in most of them and as the precomposed U+095C in three.
const HINDI_0_99 = (
  'शून्य एक दो तीन चार पाँच छः सात आठ नौ ' +
  'दस ग्यारह बारह तेरह चौदह पंद्रह सोलह सत्रह अठ्ठारह उन्नीस ' +
  'बीस इक्कीस बाईस तेईस चौबीस पच्चीस छब्बीस सत्ताईस अठ्ठाईस उन्तीस ' +
  'तीस इक्तीस बत्तीस तैंतीस चौंतीस पैंतीस छतीस सैंतीस अड़तीस उन्तालीस ' +
  'चालीस इक्तालीस बयालीस तैतालीस चवालीस पैंतालीस छियालीस सत्तालीस अ\u095Cतालीस उन्चास ' +
  'पचास इकावन बावन तिरपन चौवन पचपन छप्पन सत्तावन अठ्ठावन उनसठ ' +
  'साठ इकसठ बासठ तिरसठ चौंसठ पैंसठ छियासठ स\u095Cसठ अ\u095Cसठ उनहत्तर ' +
  'सत्तर एकहत्तर बहत्तर तिहत्तर चौहत्तर पछत्तर छिहत्तर सतहत्तर अठहत्तर उन्नासी ' +
  'अस्सी इक्यासी बयासी तिरासी चौरासी पचासी छियासी सत्तासी अठ्ठासी नवासी ' +
  'नब्बे इक्यानवे बानवे तिरानवे चौरानवे पछानवे छ्यानवे सत्तानवे अठ्ठानवे निन्यानवे'
).split(' ');

/** Hindi counting, which Word keeps to 1…9999: एक हजार दो सौ चौंतीस. */
function hindi(m: number): string {
  const thousands = Math.floor(m / 1000);
  const hundreds = Math.floor(m / 100) % 10;
  const rest = m % 100;
  return [
    thousands ? `${HINDI_0_99[thousands]!} हजार` : '',
    hundreds ? `${HINDI_0_99[hundreds]!} सौ` : '',
    rest ? HINDI_0_99[rest]! : '',
  ]
    .filter(Boolean)
    .join(' ');
}

const THAI_ONES = ['ศูนย์', 'หนึ่ง', 'สอง', 'สาม', 'สี่', 'ห้า', 'หก', 'เจ็ด', 'แปด', 'เก้า'];
const THAI_UNITS = ['', 'สิบ', 'ร้อย', 'พัน', 'หมื่น', 'แสน', 'ล้าน'];

/** Thai counting: สิบเอ็ด, ยี่สิบ, หนึ่งร้อยเอ็ด — a last one after others is เอ็ด. */
function thai(n: number): string {
  if (n === 0) return THAI_ONES[0]!;
  const ds = String(n).split('').map(Number);
  if (ds.length > THAI_UNITS.length) return String(n);
  return ds
    .map((d, i) => {
      const place = ds.length - 1 - i;
      if (d === 0) return '';
      if (place === 0) return d === 1 && ds.length > 1 ? 'เอ็ด' : THAI_ONES[d]!;
      if (place === 1) return (d === 1 ? '' : d === 2 ? 'ยี่' : THAI_ONES[d]!) + THAI_UNITS[1]!;
      return THAI_ONES[d]! + THAI_UNITS[place]!;
    })
    .join('');
}
