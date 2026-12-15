/* =========================================================================
   Numbers engine — Arabic & French number words and speech parsing.
   No dependencies. Works in the browser (window.Numbers) and in Node.
   ========================================================================= */
const Numbers = (function () {
  'use strict';

  const AR_DIACRITICS = /[\u0610-\u061A\u064B-\u065F\u0670\u06D6-\u06ED\u0640]/g;
  const MAX_ABS = 999999999999; // 999 999 999 999

  function round6(n) {
    return Math.round(n * 1e6) / 1e6;
  }

  function latinDigits(value) {
    return String(value == null ? '' : value)
      .replace(/[٠-٩]/g, (d) => String(d.charCodeAt(0) - 0x0660))
      .replace(/[۰-۹]/g, (d) => String(d.charCodeAt(0) - 0x06f0))
      .replace(/٫/g, '.')
      .replace(/٬/g, '');
  }

  function normalizeArabic(input) {
    if (input == null) return '';
    let s = latinDigits(input).toLowerCase();
    s = s.replace(AR_DIACRITICS, '');
    s = s
      .replace(/[أإآٱ]/g, 'ا')
      .replace(/[ىئ]/g, 'ي')
      .replace(/ؤ/g, 'و')
      .replace(/ة/g, 'ه')
      .replace(/ـ/g, '');
    s = s.replace(/[^\u0621-\u064Aa-z0-9.\s]/g, ' ');
    return s.replace(/\s+/g, ' ').trim();
  }

  function normalizeFrench(input) {
    if (input == null) return '';
    let s = latinDigits(input).toLowerCase();
    try {
      s = s.normalize('NFD').replace(/[\u0300-\u036f]/g, '');
    } catch (e) {
      /* very old engines */
    }
    s = s.replace(/[’'`´]/g, ' ').replace(/-/g, ' ');
    s = s.replace(/[^a-z0-9.\s]/g, ' ');
    return s.replace(/\s+/g, ' ').trim();
  }

  /* ------------------------------------------------------------------ */
  /* Dictionaries (keys are normalized: no hamza, no tashkeel)          */
  /* ------------------------------------------------------------------ */

  const AR_NUMBERS = {
    'صفر': 0,
    'واحد': 1, 'واحدا': 1, 'واحده': 1, 'احد': 1, 'وحد': 1, 'وحده': 1,
    'اول': 1,
    'اثنان': 2, 'اثنين': 2, 'اثنتان': 2, 'اثنتين': 2, 'اثنا': 2, 'اثني': 2,
    'ثلاث': 3, 'ثلاثه': 3, 'تلات': 3, 'تلاته': 3,
    'اربع': 4, 'اربعه': 4,
    'خمس': 5, 'خمسه': 5,
    'ست': 6, 'سته': 6,
    'سبع': 7, 'سبعه': 7,
    'تلاتاشر': 13, 'تلاتاشره': 13,
    'اربعتاشر': 14, 'اربعتاشره': 14,
    'خمستاشر': 15, 'خمستاشره': 15,
    'ستاشر': 16, 'ستاشره': 16,
    'سبعتاشر': 17, 'سبعتاشره': 17, 'سبعطاش': 17, 'سبعطاشره': 17,
    'تمنطاشر': 18, 'تمنطاشره': 18, 'تمانطاشر': 18, 'تمانطاشره': 18,
    'تسعتاشر': 19, 'تسعتاشره': 19,
    'ثمان': 8, 'ثمانيه': 8, 'تمن': 8, 'تمنه': 8, 'تمان': 8, 'تمانين': 8,
    'تمانيه': 8, 'تمانه': 8,
    'تسع': 9, 'تسعه': 9,
    'عشر': 10, 'عشره': 10,
    'عشرون': 20, 'عشرين': 20,
    'ثلاثون': 30, 'ثلاثين': 30, 'تلاتون': 30, 'تلاتين': 30,
    'اربعون': 40, 'اربعين': 40,
    'خمسون': 50, 'خمسين': 50,
    'ستون': 60, 'ستين': 60,
    'سبعون': 70, 'سبعين': 70,
    'ثمانون': 80, 'ثمانين': 80,
    'تسعون': 90, 'تسعين': 90,
    'ميه': 100, 'مايه': 100, 'مئات': 100,
    'ميتان': 200, 'مايتان': 200, 'ميتين': 200, 'مايتين': 200,
    'ثلاثميه': 300, 'ثلاثمايه': 300, 'تلتميه': 300,
    'اربعميه': 400, 'اربعمايه': 400,
    'خمسميه': 500, 'خمسمايه': 500,
    'ستميه': 600, 'ستمايه': 600,
    'سبعميه': 700, 'سبعمايه': 700,
    'ثمانميه': 800, 'ثمانمايه': 800,
    'تسعميه': 900, 'تسعمايه': 900,
  };

  const AR_SCALES = {
    'الف': 1000, 'الفا': 1000, 'الاف': 1000,
    'مليون': 1e6, 'مليونا': 1e6, 'ملايين': 1e6,
    'مليار': 1e9, 'مليارا': 1e9, 'مليارات': 1e9,
    'بليون': 1e9, 'بليونا': 1e9, 'بلايين': 1e9,
  };

  const AR_DUALS = {
    'الفان': 2000, 'الفين': 2000,
    'مليونان': 2e6, 'مليونين': 2e6,
    'ملياران': 2e9, 'مليارين': 2e9,
    'بليونان': 2e9, 'بليونين': 2e9,
  };

  const AR_FILLERS = new Set([
    'الرقم', 'رقم', 'العدد', 'عدد', 'هو', 'هي', 'ثم', 'التالي', 'التالى',
  ]);
  const AR_NEGATIVE = new Set(['سالب', 'ناقص', 'سلب']);
  const AR_DECIMAL = new Set(['فاصله', 'فاصل', 'نقطه', 'نقط']);
  const AR_HALF = new Set(['نصف', 'النصف', 'ونصف', 'والنصف', 'نص', 'النص', 'ونص', 'والنص']);
  // Normalized minute-unit words ("دقيقة" -> "دقيقه", "دقائق" -> "دقايق").
  const AR_TIME_UNITS = new Set(['دقيقه', 'دقايق', 'دقيقتين', 'دقيقتان']);

  const FR_NUMBERS = {
    'zero': 0, 'un': 1, 'une': 1, 'deux': 2, 'trois': 3, 'quatre': 4,
    'cinq': 5, 'six': 6, 'sept': 7, 'huit': 8, 'neuf': 9,
    'dix': 10, 'onze': 11, 'douze': 12, 'treize': 13, 'quatorze': 14,
    'quinze': 15, 'seize': 16,
    'vingt': 20, 'vingts': 20, 'trente': 30, 'quarante': 40,
    'cinquante': 50, 'soixante': 60,
    'quatrevingt': 80, 'quatrevingts': 80,
    'cent': 100, 'cents': 100,
    'mille': 1000,
    'million': 1e6, 'millions': 1e6,
    'milliard': 1e9, 'milliards': 1e9,
  };

  const FR_FILLERS = new Set([
    'le', 'la', 'les', 'nombre', 'numero', 'chiffre', 'est', 'et',
  ]);
  const FR_NEGATIVE = new Set(['moins', 'moin']);
  const FR_DECIMAL = new Set(['virgule']);
  const FR_HALF = new Set(['demi', 'demie', 'demis', 'demies', 'moitie']);

  /* ------------------------------------------------------------------ */
  /* Speech text -> number                                              */
  /* ------------------------------------------------------------------ */

  function parseDigits(raw) {
    let s = latinDigits(raw).trim();
    s = s.replace(/[−–—]/g, '-').replace(/[\u00a0\u202f]/g, ' ');
    // Dictation numbers such as 12:30 represent 12.5, not a clock time.
    const clockLike = s.match(/^([+-]?)(\d{1,12}):([0-5]\d)$/);
    if (clockLike) {
      const whole = Number(clockLike[2]);
      const minutes = Number(clockLike[3]);
      const value = round6((clockLike[1] === '-' ? -1 : 1)
        * (whole + (minutes / 60)));
      return value;
    }
    // Thousands separators written as spaces or apostrophes: 1 250 / 1'250.
    s = s.replace(/(\d)['\u2019\u02bc ](?=\d{3}(?!\d))/g, '$1');
    // English-style grouping: 1,250 / 1,234.5 (comma between 3-digit groups).
    if (/^-?\d{1,3}(?:,\d{3})+(?:\.\d+)?$/.test(s)) {
      s = s.replace(/,/g, '');
    }
    s = s.replace(',', '.');
    if (!/^-?\d+(?:\.\d+)?$/.test(s)) return null;
    const v = Number(s);
    return Number.isFinite(v) ? round6(v) : null;
  }

  function directArabic(token) {
    if (Object.prototype.hasOwnProperty.call(AR_DUALS, token)) {
      return { kind: 'dual', value: AR_DUALS[token] };
    }
    if (Object.prototype.hasOwnProperty.call(AR_SCALES, token)) {
      return { kind: 'scale', value: AR_SCALES[token] };
    }
    if (Object.prototype.hasOwnProperty.call(AR_NUMBERS, token)) {
      return { kind: 'num', value: AR_NUMBERS[token] };
    }
    return null;
  }

  function lookupArabic(token, depth) {
    depth = depth || 0;
    const direct = directArabic(token);
    if (direct) return direct;
    if (depth < 3) {
      if (token.length > 2 && token[0] === 'و') {
        const stripped = lookupArabic(token.slice(1), depth + 1);
        if (stripped) return stripped;
      }
      if (token.length > 3 && token.slice(0, 2) === 'ال') {
        const stripped = lookupArabic(token.slice(2), depth + 1);
        if (stripped) return stripped;
      }
    }
    return null;
  }

  function sumArabic(tokens) {
    let total = 0;
    let current = 0;
    let seen = false;
    for (const token of tokens) {
      if (!token || token === 'و' || AR_FILLERS.has(token)) continue;
      const info = lookupArabic(token);
      if (!info) return null;
      seen = true;
      if (info.kind === 'dual' || info.kind === 'scale') {
        total += (current || 1) * info.value;
        current = 0;
      } else if (info.value === 100 && current >= 3 && current <= 9) {
        // "ثلاث مئة" = 300 (also covers "تسع مِئات")
        current *= 100;
      } else {
        current += info.value;
      }
    }
    return seen ? total + current : null;
  }

  function parseArabicWhole(tokens) {
    const value = sumArabic(tokens);
    if (value != null) return value;
    return parseDigits(tokens.join(' '));
  }

  function isArabicHalfMinuteToken(token) {
    if (!token) return false;
    const stripped = token.length > 1 && token[0] === 'و' ? token.slice(1) : token;
    if (/^\d+$/.test(stripped)) return Number(stripped) === 30;
    if (['ثلاثين', 'ثلاثون', 'تلاتين', 'تلاتون', 'ثلثين', 'ثلثون'].includes(stripped)) return true;
    const info = lookupArabic(token);
    return !!info && info.kind === 'num' && info.value === 30;
  }

  function decimalDigitsArabic(tokens) {
    const digits = [];
    let allSingle = tokens.length > 0;
    for (const token of tokens) {
      const info = lookupArabic(token);
      if (!info || info.kind !== 'num' || info.value > 9) {
        allSingle = false;
        break;
      }
      digits.push(String(info.value));
    }
    if (allSingle) return digits.join('');
    const value = sumArabic(tokens);
    return value == null ? null : String(value);
  }

  function parseArabicWords(raw) {
    const normalized = normalizeArabic(raw);
    if (!normalized) return null;
    // Recognition often ends a one-word utterance with a period ("واحد.").
    let tokens = normalized.split(/\s+/).map((t) => t.replace(/\.+$/, '')).filter(Boolean);
    let negative = false;
    if (tokens.length > 1 && AR_NEGATIVE.has(tokens[0])) {
      negative = true;
      tokens = tokens.slice(1);
    }
    let value = null;
    // Speech recognition often hears "عشرة ونصف" as a clock time,
    // "عشرة وثلاثين دقيقة" (10:30). In dictation that means 10.5, not 40.
    // A trailing minute unit is dropped; without it, "عشرة وثلاثين"
    // remains the ordinary number 40.
    let hadTimeUnit = false;
    while (tokens.length && AR_TIME_UNITS.has(tokens[tokens.length - 1])) {
      hadTimeUnit = true;
      tokens.pop();
    }
    if (hadTimeUnit && tokens.length > 1
      && isArabicHalfMinuteToken(tokens[tokens.length - 1])) {
      const wholeTokens = tokens.slice(0, -1)
        .filter((token) => !AR_HALF.has(token) && token !== 'و' && !AR_TIME_UNITS.has(token));
      const whole = wholeTokens.length ? parseArabicWhole(wholeTokens) : null;
      if (whole != null) value = whole + 0.5;
    }
    const hasHalf = tokens.some((token) => AR_HALF.has(token));
    if (value != null) {
      // Misheard "... وثلاثين دقيقة" half already handled above.
    } else if (hasHalf) {
      const wholeTokens = tokens.filter((token) => (
        !AR_HALF.has(token) && token !== 'و' && !AR_TIME_UNITS.has(token)
      ));
      const whole = wholeTokens.length ? parseArabicWhole(wholeTokens) : 0;
      if (whole != null) value = whole + 0.5;
    } else {
      const decimalIndex = tokens.findIndex((t) => AR_DECIMAL.has(t));
      if (decimalIndex >= 0) {
        const left = sumArabic(tokens.slice(0, decimalIndex));
        const rightTokens = tokens.slice(decimalIndex + 1).filter((t) => t !== 'و');
        const right = decimalDigitsArabic(rightTokens);
        if (left != null && right != null) value = round6(left + Number('0.' + right));
      } else {
        value = sumArabic(tokens);
      }
    }
    if (value == null) return null;
    return negative ? -value : value;
  }

  function sumFrench(tokens) {
    let total = 0;
    let current = 0;
    let seen = false;
    for (const token of tokens) {
      if (!token || FR_FILLERS.has(token)) continue;
      if (!Object.prototype.hasOwnProperty.call(FR_NUMBERS, token)) return null;
      const value = FR_NUMBERS[token];
      seen = true;
      if (value === 100) {
        current = (current || 1) * 100;
      } else if (value === 1000 || value >= 1e6) {
        total += (current || 1) * value;
        current = 0;
      } else {
        current += value;
      }
    }
    return seen ? total + current : null;
  }

  function decimalDigitsFrench(tokens) {
    const digits = [];
    let allSingle = tokens.length > 0;
    for (const token of tokens) {
      if (!Object.prototype.hasOwnProperty.call(FR_NUMBERS, token) || FR_NUMBERS[token] > 9) {
        allSingle = false;
        break;
      }
      digits.push(String(FR_NUMBERS[token]));
    }
    if (allSingle) return digits.join('');
    const value = sumFrench(tokens);
    return value == null ? null : String(value);
  }

  function parseFrenchWords(raw) {
    let normalized = normalizeFrench(raw);
    if (!normalized) return null;
    normalized = normalized.replace(/quatre vingts?/g, 'quatrevingt');
    let tokens = normalized.split(/\s+/).map((t) => t.replace(/\.+$/, '')).filter(Boolean);
    let negative = false;
    if (tokens.length > 1 && FR_NEGATIVE.has(tokens[0])) {
      negative = true;
      tokens = tokens.slice(1);
    }
    let value = null;
    const hasHalf = tokens.some((token) => FR_HALF.has(token));
    if (hasHalf) {
      const hasEt = tokens.includes('et');
      const wholeTokens = tokens.filter((token) => !FR_HALF.has(token));
      let whole = wholeTokens.length ? sumFrench(wholeTokens) : 0;
      if (whole == null) {
        whole = parseDigits(wholeTokens.filter((token) => !FR_FILLERS.has(token)).join(' '));
      }
      if (whole != null) value = whole + (hasEt || whole !== 1 ? 0.5 : -0.5);
    } else {
      const decimalIndex = tokens.findIndex((t) => FR_DECIMAL.has(t));
      if (decimalIndex >= 0) {
        const left = sumFrench(tokens.slice(0, decimalIndex));
        const rightTokens = tokens.slice(decimalIndex + 1);
        const right = decimalDigitsFrench(rightTokens);
        if (left != null && right != null) value = round6(left + Number('0.' + right));
      } else {
        value = sumFrench(tokens);
      }
    }
    if (value == null) return null;
    return negative ? -value : value;
  }

  function parse(text, lang) {
    const raw = String(text == null ? '' : text).trim();
    if (!raw) return null;
    let found = parseDigits(raw);
    if (found === null) found = parseDigits(raw.replace(/[.،,;؛:!?]+$/, ''));
    if (found !== null) return Math.abs(found) <= MAX_ABS ? found : null;
    const parsers = lang === 'fr'
      ? [parseFrenchWords, parseArabicWords]
      : [parseArabicWords, parseFrenchWords];
    for (const parser of parsers) {
      const value = parser(raw);
      if (value !== null) return Math.abs(value) <= MAX_ABS ? value : null;
    }
    return null;
  }

  /* ------------------------------------------------------------------ */
  /* Number -> Arabic words                                             */
  /* ------------------------------------------------------------------ */

  const AR_ONES = ['', 'واحد', 'اثنان', 'ثلاثة', 'أربعة', 'خمسة', 'ستة', 'سبعة', 'ثمانية', 'تسعة'];
  const AR_TEENS = ['عشرة', 'أحد عشر', 'اثنا عشر', 'ثلاثة عشر', 'أربعة عشر', 'خمسة عشر', 'ستة عشر', 'سبعة عشر', 'ثمانية عشر', 'تسعة عشر'];
  const AR_TENS = ['', '', 'عشرون', 'ثلاثون', 'أربعون', 'خمسون', 'ستون', 'سبعون', 'ثمانون', 'تسعون'];
  const AR_HUNDREDS = ['', 'مئة', 'مئتان', 'ثلاثمئة', 'أربعمئة', 'خمسمئة', 'ستمئة', 'سبعمئة', 'ثمانمئة', 'تسعمئة'];

  function under1000Arabic(n) {
    const hundreds = Math.floor(n / 100);
    const rest = n % 100;
    const parts = [];
    if (hundreds) parts.push(AR_HUNDREDS[hundreds]);
    if (rest) {
      if (rest < 10) parts.push(AR_ONES[rest]);
      else if (rest === 10) parts.push('عشرة');
      else if (rest < 20) parts.push(AR_TEENS[rest - 10]);
      else {
        const tens = Math.floor(rest / 10);
        const unit = rest % 10;
        parts.push(unit ? AR_ONES[unit] + ' و' + AR_TENS[tens] : AR_TENS[tens]);
      }
    }
    return parts.join(' و');
  }

  function decimalString(n) {
    return n.toFixed(6).replace(/0+$/, '').replace(/\.$/, '');
  }

  function toArabicWords(n) {
    if (!Number.isFinite(n)) return '';
    if (n < 0) return 'سالب ' + toArabicWords(-n);
    n = round6(n);
    if (Math.abs(n) >= 1e12) return String(n);
    if (!Number.isInteger(n)) {
      const parts = decimalString(n).split('.');
      const whole = toArabicWords(parseInt(parts[0], 10));
      const fraction = parts[1].split('').map((d) => AR_ONES[Number(d)] || 'صفر').join(' ');
      return whole + ' فاصلة ' + fraction;
    }
    if (n === 0) return 'صفر';

    const groups = [
      [1e9, 'مليار', 'ملياران', 'مليارات', 'مليارًا'],
      [1e6, 'مليون', 'مليونان', 'ملايين', 'مليونًا'],
      [1000, 'ألف', 'ألفان', 'آلاف', 'ألفًا'],
    ];
    const out = [];
    let rest = n;
    for (const group of groups) {
      const value = group[0];
      const count = Math.floor(rest / value);
      rest %= value;
      if (!count) continue;
      if (count === 1) {
        out.push(group[1]);
      } else if (count === 2) {
        out.push(group[2]);
      } else {
        const tail = count % 100;
        let scaleWord = group[1];
        if (tail >= 3 && tail <= 10) scaleWord = group[3];
        else if (tail >= 11 && tail <= 99) scaleWord = group[4];
        const countWords = under1000Arabic(count).replace(/^مئتان$/, 'مئتا');
        out.push(countWords + ' ' + scaleWord);
      }
    }
    if (rest) out.push(under1000Arabic(rest));
    return out.join(' و');
  }

  /* ------------------------------------------------------------------ */
  /* Number -> French words                                             */
  /* ------------------------------------------------------------------ */

  const FR_ONES = ['zéro', 'un', 'deux', 'trois', 'quatre', 'cinq', 'six', 'sept', 'huit', 'neuf', 'dix', 'onze', 'douze', 'treize', 'quatorze', 'quinze', 'seize'];
  const FR_TENS = ['', '', 'vingt', 'trente', 'quarante', 'cinquante', 'soixante'];

  function under100French(n) {
    if (n < 17) return FR_ONES[n];
    if (n < 20) return 'dix-' + FR_ONES[n - 10];
    if (n < 70) {
      const tens = Math.floor(n / 10);
      const unit = n % 10;
      const tensWord = FR_TENS[tens];
      if (!unit) return tensWord;
      if (unit === 1) return tensWord + ' et un';
      return tensWord + '-' + FR_ONES[unit];
    }
    if (n < 80) {
      if (n === 61) return 'soixante et un';
      if (n === 71) return 'soixante et onze';
      return 'soixante-' + under100French(n - 60);
    }
    if (n === 80) return 'quatre-vingts';
    return 'quatre-vingt-' + under100French(n - 80);
  }

  function under1000French(n) {
    const hundreds = Math.floor(n / 100);
    const rest = n % 100;
    let head = '';
    if (hundreds === 1) head = 'cent';
    else if (hundreds > 1) head = FR_ONES[hundreds] + ' cent' + (rest ? '' : 's');
    if (!rest) return head;
    const tail = under100French(rest);
    return head ? head + ' ' + tail : tail;
  }

  function beforeMille(n) {
    return under1000French(n).replace(/cents$/, 'cent').replace(/vingts$/, 'vingt');
  }

  function toFrenchWords(n) {
    if (!Number.isFinite(n)) return '';
    if (n < 0) return 'moins ' + toFrenchWords(-n);
    n = round6(n);
    if (Math.abs(n) >= 1e12) return String(n);
    if (!Number.isInteger(n)) {
      const parts = decimalString(n).split('.');
      const whole = toFrenchWords(parseInt(parts[0], 10));
      const fraction = parts[1].split('').map((d) => FR_ONES[Number(d)]).join(' ');
      return whole + ' virgule ' + fraction;
    }
    if (n === 0) return 'zéro';
    const parts = [];
    const billions = Math.floor(n / 1e9);
    const millions = Math.floor((n % 1e9) / 1e6);
    const thousands = Math.floor((n % 1e6) / 1000);
    const rest = n % 1000;
    if (billions) {
      parts.push(billions === 1 ? 'un milliard' : under1000French(billions) + ' milliards');
    }
    if (millions) {
      parts.push(millions === 1 ? 'un million' : under1000French(millions) + ' millions');
    }
    if (thousands) {
      parts.push(thousands === 1 ? 'mille' : beforeMille(thousands) + ' mille');
    }
    if (rest) parts.push(under1000French(rest));
    return parts.join(' ');
  }

  return {
    MAX_ABS,
    normalizeArabic,
    normalizeFrench,
    parse,
    parseArabic: parseArabicWords,
    parseFrench: parseFrenchWords,
    toArabicWords,
    toFrenchWords,
    toWords(n, lang) {
      return lang === 'fr' ? toFrenchWords(n) : toArabicWords(n);
    },
    format(n) {
      if (!Number.isFinite(n)) return '';
      return String(round6(n));
    },
    round6,
  };
})();

if (typeof module !== 'undefined' && module.exports) module.exports = Numbers;
if (typeof window !== 'undefined') window.Numbers = Numbers;
