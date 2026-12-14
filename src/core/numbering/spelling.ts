// A list counter spelled out, as Word prints `cardinalText` and `ordinalText`.
//
// Word spells the number in the language of the item's paragraph mark. What it
// prints in each language is Word for Mac's, read back by AppleScript (`list
// string` of each item) on probe lists started at every counter below a
// thousand, every round thousand below a million, and samples beyond:
// tests/fixtures/numbering/word-number-formats.tsv. Word keeps slips of its
// own in some languages, and this follows them.

/** A language's primary subtag, lower-cased: `"de"` for `"de-AT"`. */
export function primaryLanguage(lang: string | undefined): string {
  return (lang ?? '').split(/[-_]/)[0]!.toLowerCase();
}

/**
 * `cardinalText` (or, with `ordinal`, `ordinalText`) of `n` in the language
 * `lang`, capitalized as Word writes it: "Vingt et un", "İkinci".
 */
export function spelledNumber(n: number, ordinal: boolean, lang: string | undefined): string {
  const s = spelling(lang);
  const words = ordinal ? s.ordinal(n) : s.cardinal(n);
  if (words === '') return words;
  // Turkish dots its capital i.
  const first =
    words[0] === 'i' && primaryLanguage(lang) === 'tr' ? '\u0130' : words[0]!.toUpperCase();
  return first + words.slice(1);
}

interface Spelling {
  readonly cardinal: (n: number) => string;
  readonly ordinal: (n: number) => string;
}

/** How a language spells `cardinalText` and `ordinalText` (lower case). */
function spelling(lang: string | undefined): Spelling {
  switch (primaryLanguage(lang)) {
    case 'ru':
      return { cardinal: russianCardinal, ordinal: russianOrdinal };
    case 'de':
      return { cardinal: germanCardinal, ordinal: germanOrdinal };
    case 'fr':
      return { cardinal: frenchCardinal, ordinal: frenchOrdinal };
    case 'es':
      return { cardinal: spanishCardinal, ordinal: spanishOrdinal };
    case 'it':
      return { cardinal: italianCardinal, ordinal: italianOrdinal };
    case 'pt':
      return { cardinal: portugueseCardinal, ordinal: portugueseOrdinal };
    case 'pl':
      return { cardinal: polishCardinal, ordinal: polishOrdinal };
    case 'uk':
      return { cardinal: ukrainianCardinal, ordinal: ukrainianOrdinal };
    case 'nl':
      return { cardinal: dutchCardinal, ordinal: dutchOrdinal };
    case 'tr':
      return { cardinal: turkishCardinal, ordinal: turkishOrdinal };
    case 'sv':
      return { cardinal: swedishCardinal, ordinal: swedishOrdinal };
    default:
      return { cardinal: englishCardinal, ordinal: englishOrdinal };
  }
}

const EN_ONES = [
  'zero',
  'one',
  'two',
  'three',
  'four',
  'five',
  'six',
  'seven',
  'eight',
  'nine',
  'ten',
  'eleven',
  'twelve',
  'thirteen',
  'fourteen',
  'fifteen',
  'sixteen',
  'seventeen',
  'eighteen',
  'nineteen',
];
const EN_TENS = [
  '',
  '',
  'twenty',
  'thirty',
  'forty',
  'fifty',
  'sixty',
  'seventy',
  'eighty',
  'ninety',
];
const EN_SCALES = ['', ' thousand', ' million', ' billion'];

/** "one thousand two hundred thirty-four": no "and", the tens hyphenated. */
function englishCardinal(n: number): string {
  if (n === 0) return EN_ONES[0]!;
  const below100 = (x: number): string =>
    x < 20 ? EN_ONES[x]! : EN_TENS[Math.floor(x / 10)]! + (x % 10 ? `-${EN_ONES[x % 10]!}` : '');
  const below1000 = (x: number): string => {
    const h = Math.floor(x / 100);
    const r = x % 100;
    return [h ? `${EN_ONES[h]!} hundred` : '', r ? below100(r) : ''].filter(Boolean).join(' ');
  };
  const parts: Array<string> = [];
  for (let v = n, s = 0; v > 0 && s < EN_SCALES.length; v = Math.floor(v / 1000), s++) {
    const g = v % 1000;
    if (g) parts.unshift(below1000(g) + EN_SCALES[s]!);
  }
  return parts.join(' ');
}

const EN_ORDINAL_WORDS: Readonly<Record<string, string>> = {
  one: 'first',
  two: 'second',
  three: 'third',
  five: 'fifth',
  eight: 'eighth',
  nine: 'ninth',
  twelve: 'twelfth',
};

/** The cardinal with its last word made ordinal: "twenty-first", "zeroth". */
function englishOrdinal(n: number): string {
  return englishCardinal(n).replace(/[a-z]+$/, (w) =>
    EN_ORDINAL_WORDS[w] !== undefined
      ? EN_ORDINAL_WORDS[w]
      : w.endsWith('y')
        ? `${w.slice(0, -1)}ieth`
        : `${w}th`,
  );
}

const RU_ONES = [
  'ноль',
  'один',
  'два',
  'три',
  'четыре',
  'пять',
  'шесть',
  'семь',
  'восемь',
  'девять',
];
const RU_TEENS = [
  'десять',
  'одиннадцать',
  'двенадцать',
  'тринадцать',
  'четырнадцать',
  'пятнадцать',
  'шестнадцать',
  'семнадцать',
  'восемнадцать',
  'девятнадцать',
];
const RU_TENS = [
  '',
  '',
  'двадцать',
  'тридцать',
  'сорок',
  'пятьдесят',
  'шестьдесят',
  'семьдесят',
  'восемьдесят',
  'девяносто',
];
const RU_HUNDREDS = [
  '',
  'сто',
  'двести',
  'триста',
  'четыреста',
  'пятьсот',
  'шестьсот',
  'семьсот',
  'восемьсот',
  'девятьсот',
];

/** The words of 1…999; `feminine` for the count of a тысяча (одна, две). */
function russianBelow1000(x: number, feminine: boolean): Array<string> {
  const words: Array<string> = [];
  if (x >= 100) words.push(RU_HUNDREDS[Math.floor(x / 100)]!);
  const r = x % 100;
  if (r >= 10 && r < 20) {
    words.push(RU_TEENS[r - 10]!);
  } else {
    if (r >= 20) words.push(RU_TENS[Math.floor(r / 10)]!);
    const u = r % 10;
    if (u > 0) words.push(feminine && u === 1 ? 'одна' : feminine && u === 2 ? 'две' : RU_ONES[u]!);
  }
  return words;
}

/** тысяча, тысячи or тысяч, as the count before it asks. */
function russianThousands(k: number): string {
  const two = k % 100;
  const one = k % 10;
  if (two >= 11 && two <= 14) return 'тысяч';
  if (one === 1) return 'тысяча';
  return one >= 2 && one <= 4 ? 'тысячи' : 'тысяч';
}

function russianCardinal(n: number): string {
  if (n === 0) return RU_ONES[0]!;
  if (n >= 1_000_000) return String(n);
  const k = Math.floor(n / 1000);
  const r = n % 1000;
  return [
    ...(k > 0 ? [...russianBelow1000(k, true), russianThousands(k)] : []),
    ...(r > 0 ? russianBelow1000(r, false) : []),
  ].join(' ');
}

const RU_ORDINAL_ONES = [
  'нулевой',
  'первый',
  'второй',
  'третий',
  'четвертый',
  'пятый',
  'шестой',
  'седьмой',
  'восьмой',
  'девятый',
];
const RU_ORDINAL_TEENS = [
  'десятый',
  'одиннадцатый',
  'двенадцатый',
  'тринадцатый',
  'четырнадцатый',
  'пятнадцатый',
  'шестнадцатый',
  'семнадцатый',
  'восемнадцатый',
  'девятнадцатый',
];
const RU_ORDINAL_TENS = [
  '',
  '',
  'двадцатый',
  'тридцатый',
  'сороковой',
  'пятидесятый',
  'шестидесятый',
  'семидесятый',
  'восьмидесятый',
  'девяностый',
];
const RU_ORDINAL_HUNDREDS = [
  '',
  'сотый',
  'двухсотый',
  'трехсотый',
  'четырехсотый',
  'пятисотый',
  'шестисотый',
  'семисотый',
  'восьмисотый',
  'девятисотый',
];
// The counts of a compound ordinal (двадцатиоднотысячный), in the genitive.
const RU_GENITIVE_ONES = [
  '',
  'одно',
  'двух',
  'трех',
  'четырех',
  'пяти',
  'шести',
  'семи',
  'восьми',
  'девяти',
];
const RU_GENITIVE_TEENS = [
  'десяти',
  'одиннадцати',
  'двенадцати',
  'тринадцати',
  'четырнадцати',
  'пятнадцати',
  'шестнадцати',
  'семнадцати',
  'восемнадцати',
  'девятнадцати',
];
const RU_GENITIVE_TENS = [
  '',
  '',
  'двадцати',
  'тридцати',
  'сорока',
  'пятидесяти',
  'шестидесяти',
  'семидесяти',
  'восьмидесяти',
  'девяноста',
];
const RU_GENITIVE_HUNDREDS = [
  '',
  'сто',
  'двухсот',
  'трехсот',
  'четырехсот',
  'пятисот',
  'шестисот',
  'семисот',
  'восьмисот',
  'девятисот',
];

/**
 * Russian ordinals as Word spells them: the last word ordinal and the rest
 * cardinal (сто первый, одна тысяча сотый); a round thousand one compound
 * (двухтысячный, двадцатиоднотысячный), and the е for ё (четвертый).
 */
function russianOrdinal(n: number): string {
  if (n === 0) return RU_ORDINAL_ONES[0]!;
  if (n >= 1_000_000) return `${String(n)}-й`;
  const k = Math.floor(n / 1000);
  const r = n % 1000;
  if (r === 0) {
    const stem =
      k === 1
        ? ''
        : RU_GENITIVE_HUNDREDS[Math.floor(k / 100)]! +
          (k % 100 >= 10 && k % 100 < 20
            ? RU_GENITIVE_TEENS[(k % 100) - 10]!
            : RU_GENITIVE_TENS[Math.floor((k % 100) / 10)]! + RU_GENITIVE_ONES[k % 10]!);
    return `${stem}тысячный`;
  }
  const words = k > 0 ? [...russianBelow1000(k, true), russianThousands(k)] : [];
  const h = Math.floor(r / 100);
  const t = r % 100;
  if (t === 0) return [...words, RU_ORDINAL_HUNDREDS[h]!].join(' ');
  if (h > 0) words.push(RU_HUNDREDS[h]!);
  if (t < 10) words.push(RU_ORDINAL_ONES[t]!);
  else if (t < 20) words.push(RU_ORDINAL_TEENS[t - 10]!);
  else if (t % 10 === 0) words.push(RU_ORDINAL_TENS[t / 10]!);
  else words.push(RU_TENS[Math.floor(t / 10)]!, RU_ORDINAL_ONES[t % 10]!);
  return words.join(' ');
}

const DE_ONES = [
  'null',
  'eins',
  'zwei',
  'drei',
  'vier',
  'fünf',
  'sechs',
  'sieben',
  'acht',
  'neun',
  'zehn',
  'elf',
  'zwölf',
  'dreizehn',
  'vierzehn',
  'fünfzehn',
  'sechzehn',
  'siebzehn',
  'achtzehn',
  'neunzehn',
];
const DE_TENS = [
  '',
  '',
  'zwanzig',
  'dreißig',
  'vierzig',
  'fünfzig',
  'sechzig',
  'siebzig',
  'achtzig',
  'neunzig',
];

/** 1…99 in German; a one before something else is "ein" (einundzwanzig). */
function germanBelow100(x: number, final: boolean): string {
  if (x === 1) return final ? 'eins' : 'ein';
  if (x < 20) return DE_ONES[x]!;
  const u = x % 10;
  const tens = DE_TENS[Math.floor(x / 10)]!;
  return u === 0 ? tens : `${u === 1 ? 'ein' : DE_ONES[u]!}und${tens}`;
}

/**
 * 1…999 in German. A hundred on its own is "hundert", after a thousand
 * "einhundert" — Word writes 100 Hundert and 1100 Eintausendeinhundert.
 */
function germanBelow1000(x: number, final: boolean, afterThousand: boolean): string {
  const h = Math.floor(x / 100);
  const r = x % 100;
  const hundreds =
    h === 0 ? '' : h === 1 ? (afterThousand ? 'einhundert' : 'hundert') : `${DE_ONES[h]!}hundert`;
  return hundreds + (r > 0 ? germanBelow100(r, final) : '');
}

/** German cardinals in one word: Eintausendzweihundertvierunddreißig. */
function germanCardinal(n: number): string {
  if (n === 0) return DE_ONES[0]!;
  if (n >= 1_000_000) return String(n);
  const k = Math.floor(n / 1000);
  const r = n % 1000;
  return (
    (k > 0 ? `${germanBelow1000(k, false, false)}tausend` : '') +
    (r > 0 ? germanBelow1000(r, true, k > 0) : '')
  );
}

// The ordinals of 1–19 are their own words; Word writes 7 as "siebente".
const DE_ORDINAL_SMALL: Readonly<Record<number, string>> = {
  1: 'erste',
  3: 'dritte',
  7: 'siebente',
  8: 'achte',
};

/** German ordinals: -te up to neunzehnte, -ste from zwanzigste on. */
function germanOrdinal(n: number): string {
  if (n === 0) return 'nullte';
  if (n >= 1_000_000) return `${String(n)}.`;
  const last = n % 100;
  if (last === 0 || last >= 20) return `${germanCardinal(n)}ste`;
  const head = n - last;
  const prefix = head === 0 ? '' : germanCardinal(head);
  return prefix + (DE_ORDINAL_SMALL[last] ?? `${DE_ONES[last]!}te`);
}

// ---------------------------------------------------------------------------
// French

const FR_ONES = [
  'zéro',
  'un',
  'deux',
  'trois',
  'quatre',
  'cinq',
  'six',
  'sept',
  'huit',
  'neuf',
  'dix',
  'onze',
  'douze',
  'treize',
  'quatorze',
  'quinze',
  'seize',
  'dix-sept',
  'dix-huit',
  'dix-neuf',
];
const FR_TENS = [
  '',
  '',
  'vingt',
  'trente',
  'quarante',
  'cinquante',
  'soixante',
  'soixante',
  'quatre-vingt',
  'quatre-vingt',
];

/**
 * 1…99 in French: vingt et un, soixante et onze, quatre-vingt-un. `vingts`
 * is the s of a bare quatre-vingts, which Word keeps before mille in a
 * cardinal (quatre-vingts mille) and drops in an ordinal (quatre-vingt
 * millième).
 */
function frenchBelow100(x: number, vingts: boolean): string {
  if (x < 20) return FR_ONES[x]!;
  const t = Math.floor(x / 10);
  // Seventy and ninety count on from sixty and eighty: soixante-douze.
  const r = t === 7 || t === 9 ? x - (t - 1) * 10 : x % 10;
  if (r === 0) return t === 8 && vingts ? 'quatre-vingts' : FR_TENS[t]!;
  if ((r === 1 || r === 11) && t !== 8 && t !== 9) return `${FR_TENS[t]!} et ${FR_ONES[r]!}`;
  return `${FR_TENS[t]!}-${FR_ONES[r]!}`;
}

/** 1…999 in French; cents takes its s only at the end of the number. */
function frenchBelow1000(x: number, beforeMille: boolean, ordinal: boolean): string {
  const h = Math.floor(x / 100);
  const r = x % 100;
  const hundreds =
    h === 0 ? '' : h === 1 ? 'cent' : `${FR_ONES[h]!} cent${r === 0 && !beforeMille ? 's' : ''}`;
  const rest = r > 0 ? frenchBelow100(r, !(beforeMille && ordinal)) : '';
  return [hundreds, rest].filter(Boolean).join(' ');
}

function frenchWords(n: number, ordinal: boolean): string {
  if (n === 0) return FR_ONES[0]!;
  const k = Math.floor(n / 1000);
  const r = n % 1000;
  const thousands = k === 0 ? '' : k === 1 ? 'mille' : `${frenchBelow1000(k, true, ordinal)} mille`;
  return [thousands, r > 0 ? frenchBelow1000(r, false, ordinal) : ''].filter(Boolean).join(' ');
}

/** French cardinals, the traditional way: deux cents, deux cent un, mille. */
function frenchCardinal(n: number): string {
  return n >= 1_000_000 ? '' : frenchWords(n, false);
}

/**
 * French ordinals: premier, then the cardinal with -ième on its last word
 * (vingt et unième, cinquième, neuvième, centième, millième). Zero has none.
 */
function frenchOrdinal(n: number): string {
  if (n >= 1_000_000) return '';
  if (n === 0) return FR_ONES[0]!;
  if (n === 1) return 'premier';
  return frenchWords(n, true).replace(/[a-z]+$/, (w) => {
    if (w === 'cinq') return 'cinquième';
    if (w === 'neuf') return 'neuvième';
    const stem = w === 'cents' || w === 'vingts' ? w.slice(0, -1) : w;
    return `${stem.endsWith('e') ? stem.slice(0, -1) : stem}ième`;
  });
}

// ---------------------------------------------------------------------------
// Spanish

const ES_ONES = [
  'cero',
  'uno',
  'dos',
  'tres',
  'cuatro',
  'cinco',
  'seis',
  'siete',
  'ocho',
  'nueve',
  'diez',
  'once',
  'doce',
  'trece',
  'catorce',
  'quince',
  'dieciséis',
  'diecisiete',
  'dieciocho',
  'diecinueve',
  'veinte',
  'veintiuno',
  'veintidós',
  'veintitrés',
  'veinticuatro',
  'veinticinco',
  'veintiséis',
  'veintisiete',
  'veintiocho',
  'veintinueve',
];
const ES_TENS = [
  '',
  '',
  'veinte',
  'treinta',
  'cuarenta',
  'cincuenta',
  'sesenta',
  'setenta',
  'ochenta',
  'noventa',
];
const ES_HUNDREDS = [
  '',
  'ciento',
  'doscientos',
  'trescientos',
  'cuatrocientos',
  'quinientos',
  'seiscientos',
  'setecientos',
  'ochocientos',
  'novecientos',
];

function spanishBelow1000(x: number): string {
  const h = Math.floor(x / 100);
  const r = x % 100;
  const tens =
    r === 0
      ? ''
      : r < 30
        ? ES_ONES[r]!
        : ES_TENS[Math.floor(r / 10)]! + (r % 10 ? ` y ${ES_ONES[r % 10]!}` : '');
  return [h ? ES_HUNDREDS[h]! : '', tens].filter(Boolean).join(' ');
}

/**
 * The thousands of a Spanish cardinal as Word writes them: cien mil, ciento
 * un mil, but veintiuno mil; and with slips of its own, the accented
 * veintidós, veintitrés and veintiséis run into the mil (veintidósmil), and
 * 501 thousand is quinientosun mil.
 */
function spanishThousands(k: number): string {
  if (k === 1) return 'mil';
  if (k === 100) return 'cien mil';
  const h = Math.floor(k / 100);
  if (k % 100 === 1 && h > 0) return h === 5 ? 'quinientosun mil' : `${ES_HUNDREDS[h]!} un mil`;
  const words = spanishBelow1000(k);
  return /veinti(?:dós|trés|séis)$/.test(words) ? `${words}mil` : `${words} mil`;
}

/** Spanish cardinals: 100 is ciento on its own, as Word writes it. */
function spanishCardinal(n: number): string {
  if (n >= 1_000_000) return '';
  if (n === 0) return ES_ONES[0]!;
  const k = Math.floor(n / 1000);
  const r = n % 1000;
  return [k > 0 ? spanishThousands(k) : '', r > 0 ? spanishBelow1000(r) : '']
    .filter(Boolean)
    .join(' ');
}

const ES_ORDINAL_ONES = [
  'cero',
  'primero',
  'segundo',
  'tercero',
  'cuarto',
  'quinto',
  'sexto',
  'séptimo',
  'octavo',
  'noveno',
  'décimo',
  'undécimo',
  'duodécimo',
  'decimotercero',
  'decimocuarto',
  'decimoquinto',
  'decimosexto',
  'decimoséptimo',
  'decimoctavo',
  'decimonoveno',
];
const ES_ORDINAL_TENS = [
  '',
  '',
  'vigésimo',
  'trigésimo',
  'cuadragésimo',
  'quincuagésimo',
  'sexagésimo',
  'septuagésimo',
  'octogésimo',
  'nonagésimo',
];
// Word writes the three and four hundredth with a space before them.
const ES_ORDINAL_HUNDREDS = [
  '',
  'centésimo',
  'ducentésimo',
  ' tricentésimo',
  ' cuadringentésimo',
  'quingentésimo',
  'sexcentésimo',
  'septingentésimo',
  'octingentésimo',
  'noningentésimo',
];
// The counts of a thousandth, run together into one word before milésimo,
// as Word writes them: quincientos, sietecientos and nuevecientos among them.
const ES_THOUSANDTH_HUNDREDS = [
  '',
  'ciento',
  'doscientos',
  'trescientos',
  'cuatrocientos',
  'quincientos',
  'seiscientos',
  'sietecientos',
  'ochocientos',
  'nuevecientos',
];
const ES_THOUSANDTH_ONES = [
  '',
  '',
  'dos',
  'tres',
  'cuatro',
  'cinco',
  'seis',
  'siete',
  'ocho',
  'nueve',
];

/**
 * The thousandth of a Spanish ordinal as Word writes it: dosmilésimo,
 * cientounmilésimo, veinte milésimo. A one after tens drops out
 * (veintimilésimo, treinta y milésimo).
 */
function spanishThousandth(k: number): string {
  if (k === 1) return 'milésimo';
  if (k === 100) return 'cienmilésimo';
  const h = Math.floor(k / 100);
  const t = k % 100;
  const u = t % 10;
  let count = ES_THOUSANDTH_HUNDREDS[h]!;
  if (t === 1) count += h > 0 ? 'un' : '';
  else if (t < 10) count += ES_THOUSANDTH_ONES[t]!;
  else if (t < 20) count += ES_ONES[t]!;
  else if (t < 30) count += u === 0 ? 'veinte ' : `veinti${ES_THOUSANDTH_ONES[u]!}`;
  else count += ES_TENS[Math.floor(t / 10)]! + (u === 0 ? ' ' : ` y ${ES_THOUSANDTH_ONES[u]!}`);
  return `${count}milésimo`;
}

function spanishOrdinalBelow1000(x: number): string {
  const h = Math.floor(x / 100);
  const r = x % 100;
  const tens =
    r === 0
      ? ''
      : r < 20
        ? ES_ORDINAL_ONES[r]!
        : [ES_ORDINAL_TENS[Math.floor(r / 10)]!, r % 10 ? ES_ORDINAL_ONES[r % 10]! : '']
            .filter(Boolean)
            .join(' ');
  return [h ? ES_ORDINAL_HUNDREDS[h]! : '', tens].filter(Boolean).join(' ').replace(/^ {2}/, ' ');
}

/** Spanish ordinals, every part ordinal: milésimo ducentésimo trigésimo cuarto. */
function spanishOrdinal(n: number): string {
  if (n >= 1_000_000) return '';
  if (n === 0) return ES_ORDINAL_ONES[0]!;
  const k = Math.floor(n / 1000);
  const r = n % 1000;
  const rest = r > 0 ? spanishOrdinalBelow1000(r) : '';
  if (k === 0) return rest;
  return spanishThousandth(k) + (rest === '' ? '' : rest.startsWith(' ') ? rest : ` ${rest}`);
}

// ---------------------------------------------------------------------------
// Italian

const IT_ONES = [
  'zero',
  'uno',
  'due',
  'tre',
  'quattro',
  'cinque',
  'sei',
  'sette',
  'otto',
  'nove',
  'dieci',
  'undici',
  'dodici',
  'tredici',
  'quattordici',
  'quindici',
  'sedici',
  'diciassette',
  'diciotto',
  'diciannove',
];
const IT_TENS = [
  '',
  '',
  'venti',
  'trenta',
  'quaranta',
  'cinquanta',
  'sessanta',
  'settanta',
  'ottanta',
  'novanta',
];
const IT_ORDINAL_ONES = [
  'zero',
  'primo',
  'secondo',
  'terzo',
  'quarto',
  'quinto',
  'sesto',
  'settimo',
  'ottavo',
  'nono',
  'decimo',
];

/** 1…99 in Italian; the tens lose their vowel before uno and otto (ventuno). */
function italianBelow100(x: number): string {
  if (x < 20) return IT_ONES[x]!;
  const tens = IT_TENS[Math.floor(x / 10)]!;
  const u = x % 10;
  if (u === 0) return tens;
  return (u === 1 || u === 8 ? tens.slice(0, -1) : tens) + IT_ONES[u]!;
}

/** The hundreds of 1…999 in Italian: cento, duecento — one word with the rest. */
function italianHundreds(x: number): string {
  const h = Math.floor(x / 100);
  return h === 0 ? '' : h === 1 ? 'cento' : `${IT_ONES[h]!}cento`;
}

function italianBelow1000(x: number): string {
  return italianHundreds(x) + (x % 100 > 0 ? italianBelow100(x % 100) : '');
}

/** The thousands of an Italian number: mille, duemila, ventunomila. */
function italianThousands(k: number): string {
  return k === 0 ? '' : k === 1 ? 'mille' : `${italianBelow1000(k)}mila`;
}

/** Italian cardinals in one word: milleduecentotrentaquattro, ventitré. */
function italianCardinal(n: number): string {
  if (n >= 1_000_000) return '';
  if (n === 0) return IT_ONES[0]!;
  const words = italianThousands(Math.floor(n / 1000)) + italianBelow1000(n % 1000);
  // A three that ends a longer number takes its accent: ventitré, centotré.
  return words.length > 3 && words.endsWith('tre') ? `${words.slice(0, -1)}é` : words;
}

/** A cardinal made ordinal: its last vowel gives way to -esimo, but tre and sei keep theirs. */
function italianEsimo(word: string): string {
  return /(?:tre|sei)$/.test(word) ? `${word}esimo` : `${word.slice(0, -1)}esimo`;
}

/**
 * Italian ordinals: primo to decimo on their own, otherwise the cardinal with
 * -esimo (ventunesimo, centunesimo, duemillesimo). Cento loses its o before
 * uno, otto and ottanta in an ordinal (centottantesimo) — not in a cardinal.
 */
function italianOrdinal(n: number): string {
  if (n >= 1_000_000) return '';
  if (n <= 10) return IT_ORDINAL_ONES[n]!;
  const k = Math.floor(n / 1000);
  const r = n % 1000;
  if (r === 0) return k === 1 ? 'millesimo' : `${italianBelow1000(k)}millesimo`;
  const t = r % 100;
  let hundreds = italianHundreds(r);
  if (t === 0) return italianThousands(k) + italianEsimo(hundreds);
  if (hundreds !== '' && (t === 1 || t === 8 || Math.floor(t / 10) === 8)) {
    hundreds = hundreds.slice(0, -1);
  }
  return italianThousands(k) + hundreds + (t === 10 ? 'decimo' : italianEsimo(italianBelow100(t)));
}

// ---------------------------------------------------------------------------
// Portuguese

// Word writes the trema of the old spelling: cinqüenta, qüinquagésimo.
const PT_ONES = [
  'zero',
  'um',
  'dois',
  'três',
  'quatro',
  'cinco',
  'seis',
  'sete',
  'oito',
  'nove',
  'dez',
  'onze',
  'doze',
  'treze',
  'quatorze',
  'quinze',
  'dezesseis',
  'dezessete',
  'dezoito',
  'dezenove',
];
const PT_TENS = [
  '',
  '',
  'vinte',
  'trinta',
  'quarenta',
  'cinqüenta',
  'sessenta',
  'setenta',
  'oitenta',
  'noventa',
];
const PT_HUNDREDS = [
  '',
  'cento',
  'duzentos',
  'trezentos',
  'quatrocentos',
  'quinhentos',
  'seiscentos',
  'setecentos',
  'oitocentos',
  'novecentos',
];

function portugueseBelow100(x: number): string {
  if (x < 20) return PT_ONES[x]!;
  const u = x % 10;
  return PT_TENS[Math.floor(x / 10)]! + (u > 0 ? ` e ${PT_ONES[u]!}` : '');
}

/**
 * 1…999 in Portuguese: cento e um, duzentos e onze. A hundred on its own is
 * cem — but cento after mil (mil e cento), as Word writes it. In the count of
 * a mil Word joins the hundreds with e only to a one: cento e um mil, but
 * cento dois mil.
 */
function portugueseBelow1000(x: number, afterMil: boolean, countOfMil: boolean): string {
  if (x === 100) return afterMil ? 'cento' : 'cem';
  const h = Math.floor(x / 100);
  const r = x % 100;
  if (h === 0) return portugueseBelow100(r);
  if (r === 0) return PT_HUNDREDS[h]!;
  return `${PT_HUNDREDS[h]!}${countOfMil && r !== 1 ? ' ' : ' e '}${portugueseBelow100(r)}`;
}

/** Portuguese cardinals: mil e um, mil e duzentos, mil duzentos e um. */
function portugueseCardinal(n: number): string {
  if (n >= 1_000_000) return '';
  if (n === 0) return PT_ONES[0]!;
  const k = Math.floor(n / 1000);
  const r = n % 1000;
  const thousands = k === 0 ? '' : k === 1 ? 'mil' : `${portugueseBelow1000(k, false, true)} mil`;
  if (r === 0) return thousands;
  const rest = portugueseBelow1000(r, k > 0, false);
  if (k === 0) return rest;
  // The last part takes an e when it is below a hundred or round hundreds.
  return `${thousands}${r < 100 || r % 100 === 0 ? ' e ' : ' '}${rest}`;
}

const PT_ORDINAL_ONES = [
  'zero',
  'primeiro',
  'segundo',
  'terceiro',
  'quarto',
  'quinto',
  'sexto',
  'sétimo',
  'oitavo',
  'nono',
];
const PT_ORDINAL_TENS = [
  '',
  'décimo',
  'vigésimo',
  'trigésimo',
  'quadragésimo',
  'qüinquagésimo',
  'sexagésimo',
  'setuagésimo',
  'octogésimo',
  'nonagésimo',
];
const PT_ORDINAL_HUNDREDS = [
  '',
  'centésimo',
  'ducentésimo',
  'trecentésimo',
  'quadringentésimo',
  'qüingentésimo',
  'sexcentésimo',
  'setingentésimo',
  'octingentésimo',
  'nongentésimo',
];

/** 1…999 as a Portuguese ordinal, every part ordinal: centésimo décimo primeiro. */
function portugueseOrdinalBelow1000(x: number): string {
  const h = Math.floor(x / 100);
  const t = Math.floor((x % 100) / 10);
  const u = x % 10;
  return [PT_ORDINAL_HUNDREDS[h]!, PT_ORDINAL_TENS[t]!, u > 0 ? PT_ORDINAL_ONES[u]! : '']
    .filter(Boolean)
    .join(' ');
}

/**
 * Portuguese ordinals as Word writes them: milésimo, then the count before a
 * plural milésimos (dois milésimos, vinte e um milésimos) — but cento,
 * duzentos… milésimo for 101, 201… thousand. Round hundreds after the
 * thousandth take an e: milésimo e centésimo, milésimo centésimo primeiro.
 */
function portugueseOrdinal(n: number): string {
  if (n >= 1_000_000) return '';
  if (n === 0) return PT_ORDINAL_ONES[0]!;
  const k = Math.floor(n / 1000);
  const r = n % 1000;
  const rest = r > 0 ? portugueseOrdinalBelow1000(r) : '';
  if (k === 0) return rest;
  const thousandth =
    k === 1
      ? 'milésimo'
      : k > 100 && k % 100 === 1
        ? `${PT_HUNDREDS[Math.floor(k / 100)]!} milésimo`
        : `${portugueseBelow1000(k, false, true)} milésimos`;
  if (r === 0) return thousandth;
  return `${thousandth}${r % 100 === 0 ? ' e ' : ' '}${rest}`;
}

// ---------------------------------------------------------------------------
// Polish

const PL_ONES = [
  'zero',
  'jeden',
  'dwa',
  'trzy',
  'cztery',
  'pięć',
  'sześć',
  'siedem',
  'osiem',
  'dziewięć',
  'dziesięć',
  'jedenaście',
  'dwanaście',
  'trzynaście',
  'czternaście',
  'piętnaście',
  'szesnaście',
  'siedemnaście',
  'osiemnaście',
  'dziewiętnaście',
];
const PL_TENS = [
  '',
  '',
  'dwadzieścia',
  'trzydzieści',
  'czterdzieści',
  'pięćdziesiąt',
  'sześćdziesiąt',
  'siedemdziesiąt',
  'osiemdziesiąt',
  'dziewięćdziesiąt',
];
const PL_HUNDREDS = [
  '',
  'sto',
  'dwieście',
  'trzysta',
  'czterysta',
  'pięćset',
  'sześćset',
  'siedemset',
  'osiemset',
  'dziewięćset',
];

/** The words of 1…99 in Polish. */
function polishBelow100(x: number): Array<string> {
  if (x === 0) return [];
  if (x < 20) return [PL_ONES[x]!];
  return [PL_TENS[Math.floor(x / 10)]!, ...(x % 10 ? [PL_ONES[x % 10]!] : [])];
}

function polishBelow1000(x: number): Array<string> {
  const h = Math.floor(x / 100);
  return [...(h ? [PL_HUNDREDS[h]!] : []), ...polishBelow100(x % 100)];
}

/** tysiąc, tysiące or tysięcy after a count of them, and tysiąc for one alone. */
function polishThousands(k: number): Array<string> {
  if (k === 0) return [];
  if (k === 1) return ['tysiąc'];
  const one = k % 10;
  const two = k % 100;
  const word = one >= 2 && one <= 4 && (two < 12 || two > 14) ? 'tysiące' : 'tysięcy';
  return [...polishBelow1000(k), word];
}

function polishCardinal(n: number): string {
  if (n >= 1_000_000) return '';
  if (n === 0) return PL_ONES[0]!;
  return [...polishThousands(Math.floor(n / 1000)), ...polishBelow1000(n % 1000)].join(' ');
}

const PL_ORDINAL_ONES = [
  'zerowy',
  'pierwszy',
  'drugi',
  'trzeci',
  'czwarty',
  'piąty',
  'szósty',
  'siódmy',
  'ósmy',
  'dziewiąty',
  'dziesiąty',
  'jedenasty',
  'dwunasty',
  'trzynasty',
  'czternasty',
  'piętnasty',
  'szesnasty',
  'siedemnasty',
  'osiemnasty',
  'dziewiętnasty',
];
const PL_ORDINAL_TENS = [
  '',
  '',
  'dwudziesty',
  'trzydziesty',
  'czterdziesty',
  'pięćdziesiąty',
  'sześćdziesiąty',
  'siedemdziesiąty',
  'osiemdziesiąty',
  'dziewięćdziesiąty',
];
// Word writes trzysetny and czterysetny for the 300th and 400th.
const PL_ORDINAL_HUNDREDS = [
  '',
  'setny',
  'dwusetny',
  'trzysetny',
  'czterysetny',
  'pięćsetny',
  'sześćsetny',
  'siedemsetny',
  'osiemsetny',
  'dziewięćsetny',
];

// The counts of a round thousandth, run into one word with tysięczny
// (dwudziestojednotysięczny), with Word's own spelling of several of them
// (piącio-, szeącio-, óąmio-, dziewiącio-).
const PL_THOUSANDTH_ONES = [
  '',
  'jedno',
  'dwu',
  'trzy',
  'cztero',
  'piącio',
  'szeącio',
  'siedmio',
  'óąmio',
  'dziewiącio',
  'dziesiącio',
  'jedenasto',
  'dwunasto',
  'trzynasto',
  'czternasto',
  'piętnasto',
  'szesnasto',
  'siedemnasto',
  'osiemnasto',
  'dziewiętnasto',
];
const PL_THOUSANDTH_TENS = [
  '',
  '',
  'dwudziesto',
  'trzydziesto',
  'czterdziesto',
  'pięćdziesiącio',
  'sześćdziesiącio',
  'siedemdziesiącio',
  'osiemdziesiącio',
  'dziewięćdziesiącio',
];
const PL_THOUSANDTH_HUNDREDS = [
  '',
  'stu',
  'dwustu',
  'trzystu',
  'czterystu',
  'pięćset',
  'sześćset',
  'siedemset',
  'osiemset',
  'dziewięćset',
];

/** A round Polish thousandth: tysiączny, as Word writes it, dwutysięczny, stutysięczny. */
function polishThousandth(k: number): string {
  if (k === 1) return 'tysiączny';
  const t = k % 100;
  const count =
    PL_THOUSANDTH_HUNDREDS[Math.floor(k / 100)]! +
    (t < 20
      ? PL_THOUSANDTH_ONES[t]!
      : PL_THOUSANDTH_TENS[Math.floor(t / 10)]! + PL_THOUSANDTH_ONES[t % 10]!);
  return `${count}tysięczny`;
}

/**
 * Polish ordinals: the tens and the ones ordinal, what comes before them
 * cardinal (tysiąc dwieście trzydziesty czwarty); round hundreds ordinal
 * (dwusetny) and round thousands one word (dwutysięczny). After a round
 * number of tens of thousands Word runs tysięcy into what follows
 * (dwadzieścia tysięcypierwszy).
 */
function polishOrdinal(n: number): string {
  if (n >= 1_000_000) return '';
  if (n === 0) return PL_ORDINAL_ONES[0]!;
  const k = Math.floor(n / 1000);
  const r = n % 1000;
  if (r === 0) return polishThousandth(k);
  const h = Math.floor(r / 100);
  const t = r % 100;
  const words: Array<string> = [];
  if (t === 0) {
    words.push(PL_ORDINAL_HUNDREDS[h]!);
  } else {
    if (h > 0) words.push(PL_HUNDREDS[h]!);
    if (t < 20) words.push(PL_ORDINAL_ONES[t]!);
    else {
      words.push(PL_ORDINAL_TENS[Math.floor(t / 10)]!);
      if (t % 10) words.push(PL_ORDINAL_ONES[t % 10]!);
    }
  }
  const thousands = polishThousands(k).join(' ');
  if (thousands === '') return words.join(' ');
  return thousands + (k % 10 === 0 && k % 100 >= 20 ? '' : ' ') + words.join(' ');
}

// ---------------------------------------------------------------------------
// Ukrainian (Word writes the apostrophe as U+0027)

const UK_ONES = [
  'нуль',
  'один',
  'два',
  'три',
  'чотири',
  "п'ять",
  'шість',
  'сім',
  'вісім',
  "дев'ять",
  'десять',
  'одинадцять',
  'дванадцять',
  'тринадцять',
  'чотирнадцять',
  "п'ятнадцять",
  'шістнадцять',
  'сімнадцять',
  'вісімнадцять',
  "дев'ятнадцять",
];
const UK_TENS = [
  '',
  '',
  'двадцять',
  'тридцять',
  'сорок',
  "п'ятдесят",
  'шістдесят',
  'сімдесят',
  'вісімдесят',
  "дев'яносто",
];
const UK_HUNDREDS = [
  '',
  'сто',
  'двісті',
  'триста',
  'чотириста',
  "п'ятсот",
  'шістсот',
  'сімсот',
  'вісімсот',
  "дев'ятсот",
];

/** The words of 1…999; `feminine` for the count of a тисяча (одна, дві). */
function ukrainianBelow1000(x: number, feminine: boolean): Array<string> {
  const words: Array<string> = [];
  const h = Math.floor(x / 100);
  const r = x % 100;
  if (h > 0) words.push(UK_HUNDREDS[h]!);
  if (r > 0 && r < 20) words.push(feminine && r <= 2 ? ['', 'одна', 'дві'][r]! : UK_ONES[r]!);
  else if (r >= 20) {
    words.push(UK_TENS[Math.floor(r / 10)]!);
    const u = r % 10;
    if (u > 0) words.push(feminine && u <= 2 ? ['', 'одна', 'дві'][u]! : UK_ONES[u]!);
  }
  return words;
}

/**
 * тисяча, тисячі or тисяч with their count; one alone is тисяча, and so,
 * as Word writes it, is one after hundreds (сто тисяча for 101 000).
 */
function ukrainianThousands(k: number): Array<string> {
  if (k === 0) return [];
  if (k === 1) return ['тисяча'];
  const one = k % 10;
  const two = k % 100;
  if (two === 1) return [UK_HUNDREDS[Math.floor(k / 100)]!, 'тисяча'];
  const word =
    two >= 11 && two <= 14
      ? 'тисяч'
      : one === 1
        ? 'тисяча'
        : one >= 2 && one <= 4
          ? 'тисячі'
          : 'тисяч';
  return [...ukrainianBelow1000(k, true), word];
}

function ukrainianCardinal(n: number): string {
  if (n >= 1_000_000) return '';
  if (n === 0) return UK_ONES[0]!;
  return [...ukrainianThousands(Math.floor(n / 1000)), ...ukrainianBelow1000(n % 1000, false)].join(
    ' ',
  );
}

const UK_ORDINAL_ONES = [
  'нульовий',
  'перший',
  'другий',
  'третій',
  'четвертий',
  "п'ятий",
  'шостий',
  'сьомий',
  'восьмий',
  "дев'ятий",
  'десятий',
  'одинадцятий',
  'дванадцятий',
  'тринадцятий',
  'чотирнадцятий',
  "п'ятнадцятий",
  'шістнадцятий',
  'сімнадцятий',
  'вісімнадцятий',
  "дев'ятнадцятий",
];
const UK_ORDINAL_TENS = [
  '',
  '',
  'двадцятий',
  'тридцятий',
  'сороковий',
  "п'ятдесятий",
  'шістдесятий',
  'сімдесятий',
  'вісімдесятий',
  "дев'яностий",
];
const UK_ORDINAL_HUNDREDS = [
  '',
  'сотий',
  'двохсотий',
  'трьохсотий',
  'чотирьохсотий',
  "п'ятисотий",
  'шестисотий',
  'семисотий',
  'восьмисотий',
  "дев'ятисотий",
];

// The counts of a round thousandth, in the genitive, run into one word with
// тисячний (двохсоттисячний).
const UK_THOUSANDTH_ONES = [
  '',
  'одно',
  'двох',
  'трьох',
  'чотирьох',
  "п'яти",
  'шести',
  'семи',
  'восьми',
  "дев'яти",
  'десяти',
  'одинадцяти',
  'дванадцяти',
  'тринадцяти',
  'чотирнадцяти',
  "п'ятнадцяти",
  'шістнадцяти',
  'сімнадцяти',
  'вісімнадцяти',
  "дев'ятнадцяти",
];
const UK_THOUSANDTH_TENS = [
  '',
  '',
  'двадцяти',
  'тридцяти',
  'сорока',
  "п'ятдесяти",
  'шістдесяти',
  'сімдесяти',
  'вісімдесяти',
  "дев'яносто",
];
const UK_THOUSANDTH_HUNDREDS = [
  '',
  'сто',
  'двохсот',
  'трьохсот',
  'чотирьохсот',
  "п'ятисот",
  'шестисот',
  'семисот',
  'восьмисот',
  "дев'ятисот",
];

/**
 * A round Ukrainian thousandth: тисячний, двохтисячний, стооднотисячний; a
 * one after tens Word writes twice (двадцятиодна однотисячний).
 */
function ukrainianThousandth(k: number): string {
  if (k === 1) return 'тисячний';
  const t = k % 100;
  const u = t % 10;
  const count =
    UK_THOUSANDTH_HUNDREDS[Math.floor(k / 100)]! +
    (t < 20
      ? UK_THOUSANDTH_ONES[t]!
      : UK_THOUSANDTH_TENS[Math.floor(t / 10)]! + (u === 1 ? 'одна одно' : UK_THOUSANDTH_ONES[u]!));
  return `${count}тисячний`;
}

/** Ukrainian ordinals: the last word ordinal, the rest cardinal (сто перший). */
function ukrainianOrdinal(n: number): string {
  if (n >= 1_000_000) return '';
  if (n === 0) return UK_ORDINAL_ONES[0]!;
  const k = Math.floor(n / 1000);
  const r = n % 1000;
  if (r === 0) return ukrainianThousandth(k);
  const words = ukrainianThousands(k);
  const h = Math.floor(r / 100);
  const t = r % 100;
  if (t === 0) return [...words, UK_ORDINAL_HUNDREDS[h]!].join(' ');
  if (h > 0) words.push(UK_HUNDREDS[h]!);
  if (t < 20) words.push(UK_ORDINAL_ONES[t]!);
  else if (t % 10 === 0) words.push(UK_ORDINAL_TENS[t / 10]!);
  else words.push(UK_TENS[Math.floor(t / 10)]!, UK_ORDINAL_ONES[t % 10]!);
  return words.join(' ');
}

// ---------------------------------------------------------------------------
// Dutch

const NL_ONES = [
  'nul',
  'één',
  'twee',
  'drie',
  'vier',
  'vijf',
  'zes',
  'zeven',
  'acht',
  'negen',
  'tien',
  'elf',
  'twaalf',
  'dertien',
  'veertien',
  'vijftien',
  'zestien',
  'zeventien',
  'achttien',
  'negentien',
];
const NL_TENS = [
  '',
  '',
  'twintig',
  'dertig',
  'veertig',
  'vijftig',
  'zestig',
  'zeventig',
  'tachtig',
  'negentig',
];

/** 1…99 in Dutch, the ones before the tens: éénentwintig, tweeëntwintig. */
function dutchBelow100(x: number): string {
  if (x < 20) return NL_ONES[x]!;
  const u = x % 10;
  const tens = NL_TENS[Math.floor(x / 10)]!;
  if (u === 0) return tens;
  return NL_ONES[u]! + (u === 2 || u === 3 ? 'ën' : 'en') + tens;
}

/** 1…999 in Dutch, one word: éénhonderdéén, as Word writes it. */
function dutchBelow1000(x: number): string {
  const h = Math.floor(x / 100);
  const r = x % 100;
  return (h > 0 ? `${NL_ONES[h]!}honderd` : '') + (r > 0 ? dutchBelow100(r) : '');
}

/**
 * The thousands of a Dutch number as Word writes them: duizend alone,
 * éénduizend before more, and a space before duizend after a count that
 * ends in twenty or more (twintig duizend, éénhonderdtwaalfduizend).
 */
function dutchThousands(k: number, alone: boolean): string {
  if (k === 0) return '';
  if (k === 1) return alone ? 'duizend' : 'éénduizend';
  return dutchBelow1000(k) + (k % 100 >= 20 ? ' duizend' : 'duizend');
}

function dutchCardinal(n: number): string {
  if (n >= 1_000_000) return '';
  if (n === 0) return NL_ONES[0]!;
  const r = n % 1000;
  return dutchThousands(Math.floor(n / 1000), r === 0) + (r > 0 ? dutchBelow1000(r) : '');
}

const NL_ORDINAL_ONES: Readonly<Record<number, string>> = {
  0: 'nulde',
  1: 'eerste',
  3: 'derde',
  8: 'achtste',
};

/** Dutch ordinals: -de up to negentiende, -ste from twintigste on, eerste and derde their own. */
function dutchOrdinal(n: number): string {
  if (n >= 1_000_000) return '';
  const last = n % 100;
  if (last >= 20 || (last === 0 && n > 0)) return `${dutchCardinal(n)}ste`;
  const head = dutchThousands(Math.floor(n / 1000), false) + dutchBelow1000((n % 1000) - last);
  return head + (NL_ORDINAL_ONES[last] ?? `${NL_ONES[last]!}de`);
}

// ---------------------------------------------------------------------------
// Turkish

const TR_ONES = ['sıfır', 'bir', 'iki', 'üç', 'dört', 'beş', 'altı', 'yedi', 'sekiz', 'dokuz'];
const TR_TENS = ['', 'on', 'yirmi', 'otuz', 'kırk', 'elli', 'altmış', 'yetmiş', 'seksen', 'doksan'];

/** 1…999 in Turkish, one word as Word writes it: yüzbir, ikiyüzotuzdört. */
function turkishBelow1000(x: number): string {
  const h = Math.floor(x / 100);
  return (
    (h === 0 ? '' : h === 1 ? 'yüz' : `${TR_ONES[h]!}yüz`) +
    TR_TENS[Math.floor((x % 100) / 10)]! +
    (x % 10 > 0 ? TR_ONES[x % 10]! : '')
  );
}

/** Turkish cardinals in one word: bin for a thousand, binikiyüzotuzdört. */
function turkishCardinal(n: number): string {
  if (n >= 1_000_000) return '';
  if (n === 0) return TR_ONES[0]!;
  const k = Math.floor(n / 1000);
  return (
    (k === 0 ? '' : k === 1 ? 'bin' : `${turkishBelow1000(k)}bin`) + turkishBelow1000(n % 1000)
  );
}

/**
 * Turkish ordinals: the cardinal with -(n)ıncı in the harmony of its last
 * vowel (birinci, üçüncü, dokuzuncu, altıncı); dört softens to dördüncü.
 */
function turkishOrdinal(n: number): string {
  if (n >= 1_000_000) return '';
  const words = turkishCardinal(n).replace(/dört$/, 'dörd');
  const vowel = /[aeıioöuü](?=[^aeıioöuü]*$)/.exec(words)?.[0] ?? 'e';
  const harmony = ({ a: 'ı', ı: 'ı', e: 'i', i: 'i', o: 'u', u: 'u', ö: 'ü', ü: 'ü' } as const)[
    vowel as 'a'
  ];
  const suffix = `nc${harmony}`;
  return /[aeıioöuü]$/.test(words) ? words + suffix : `${words}${harmony}${suffix}`;
}

// ---------------------------------------------------------------------------
// Swedish

const SV_ONES = [
  'noll',
  'ett',
  'två',
  'tre',
  'fyra',
  'fem',
  'sex',
  'sju',
  'åtta',
  'nio',
  'tio',
  'elva',
  'tolv',
  'tretton',
  'fjorton',
  'femton',
  'sexton',
  'sjutton',
  'arton',
  'nitton',
];
const SV_TENS = [
  '',
  '',
  'tjugo',
  'trettio',
  'fyrtio',
  'femtio',
  'sextio',
  'sjuttio',
  'åttio',
  'nittio',
];

function swedishBelow1000(x: number): string {
  const h = Math.floor(x / 100);
  const r = x % 100;
  return (
    (h > 0 ? `${SV_ONES[h]!}hundra` : '') +
    (r === 0
      ? ''
      : r < 20
        ? SV_ONES[r]!
        : SV_TENS[Math.floor(r / 10)]! + (r % 10 ? SV_ONES[r % 10]! : ''))
  );
}

/** Swedish cardinals in one word: etthundraett, ettusentvåhundratrettiofyra. */
function swedishCardinal(n: number): string {
  if (n >= 1_000_000) return '';
  if (n === 0) return SV_ONES[0]!;
  const k = Math.floor(n / 1000);
  // ett + tusen is ettusen.
  const thousands = k === 0 ? '' : `${swedishBelow1000(k)}tusen`.replace(/tttusen$/, 'ttusen');
  return thousands + swedishBelow1000(n % 1000);
}

const SV_ORDINAL_ONES = [
  'nollte',
  'första',
  'andra',
  'tredje',
  'fjärde',
  'femte',
  'sjätte',
  'sjunde',
  'åttonde',
  'nionde',
  'tionde',
  'elfte',
  'tolfte',
  'trettonde',
  'fjortonde',
  'femtonde',
  'sextonde',
  'sjuttonde',
  'artonde',
  'nittonde',
];

/** Swedish ordinals: the last part ordinal, tjugoförsta, etthundrade, ettusende. */
function swedishOrdinal(n: number): string {
  if (n >= 1_000_000) return '';
  const last = n % 100;
  if (last === 0 && n > 0) return `${swedishCardinal(n)}de`;
  const head = n - last === 0 ? '' : swedishCardinal(n - last);
  if (last < 20) return head + SV_ORDINAL_ONES[last]!;
  const tens = SV_TENS[Math.floor(last / 10)]!;
  return head + (last % 10 ? tens + SV_ORDINAL_ONES[last % 10]! : `${tens}nde`);
}
