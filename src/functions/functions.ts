/* global clearInterval, console, setInterval */

/**
 * ============================================================
 * Number & Currency to Words – Excel Custom Functions
 * Namespace : SPELL
 *
 * =SPELL.CY(1234.56)             → One Thousand Two Hundred Thirty Four And 56/100
 * =SPELL.CY(1234.56,"NPR")       → One Thousand Two Hundred Thirty Four Rupees And Fifty Six Paise
 * =SPELL.NO(1234.56)             → One Thousand Two Hundred Thirty Four And Fifty Six
 * =SPELL.NO(1234)                → One Thousand Two Hundred Thirty Four
 * =SPELL.NOLOCAL(111234.56)      → One Lakh Eleven Thousand Two Hundred Thirty Four And Fifty Six Paise
 * =SPELL.NOLOCALU(100000)        → एक लाख रुपैयाँ
 * =SPELL.CYCODES()               → NPR, INR, USD, EUR, ...
 * ============================================================
 */

// ─── CURRENCY CONFIG ────────────────────────────────────────

interface CurrencyDef {
  major: string; majorPlural: string;
  minor: string; minorPlural: string;
  subunit: number;
}

const CCY: Record<string, CurrencyDef> = {
  NPR: { major:"Rupee",   majorPlural:"Rupees",   minor:"Paisa",   minorPlural:"Paise",    subunit:100  },
  INR: { major:"Rupee",   majorPlural:"Rupees",   minor:"Paisa",   minorPlural:"Paise",    subunit:100  },
  USD: { major:"Dollar",  majorPlural:"Dollars",  minor:"Cent",    minorPlural:"Cents",    subunit:100  },
  EUR: { major:"Euro",    majorPlural:"Euros",     minor:"Cent",    minorPlural:"Cents",    subunit:100  },
  GBP: { major:"Pound",   majorPlural:"Pounds",   minor:"Penny",   minorPlural:"Pence",    subunit:100  },
  CHF: { major:"Franc",   majorPlural:"Francs",   minor:"Rappen",  minorPlural:"Rappen",   subunit:100  },
  AUD: { major:"Dollar",  majorPlural:"Dollars",  minor:"Cent",    minorPlural:"Cents",    subunit:100  },
  CAD: { major:"Dollar",  majorPlural:"Dollars",  minor:"Cent",    minorPlural:"Cents",    subunit:100  },
  SGD: { major:"Dollar",  majorPlural:"Dollars",  minor:"Cent",    minorPlural:"Cents",    subunit:100  },
  HKD: { major:"Dollar",  majorPlural:"Dollars",  minor:"Cent",    minorPlural:"Cents",    subunit:100  },
  JPY: { major:"Yen",     majorPlural:"Yen",      minor:"",        minorPlural:"",         subunit:0    },
  CNY: { major:"Yuan",    majorPlural:"Yuan",     minor:"Fen",     minorPlural:"Fen",      subunit:100  },
  SAR: { major:"Riyal",   majorPlural:"Riyals",   minor:"Halala",  minorPlural:"Halalas",  subunit:100  },
  QAR: { major:"Riyal",   majorPlural:"Riyals",   minor:"Dirham",  minorPlural:"Dirhams",  subunit:100  },
  AED: { major:"Dirham",  majorPlural:"Dirhams",  minor:"Fils",    minorPlural:"Fils",     subunit:100  },
  KWD: { major:"Dinar",   majorPlural:"Dinars",   minor:"Fils",    minorPlural:"Fils",     subunit:1000 },
  BHD: { major:"Dinar",   majorPlural:"Dinars",   minor:"Fils",    minorPlural:"Fils",     subunit:1000 },
  OMR: { major:"Rial",    majorPlural:"Rials",    minor:"Baisa",   minorPlural:"Baisa",    subunit:1000 },
  THB: { major:"Baht",    majorPlural:"Baht",     minor:"Satang",  minorPlural:"Satang",   subunit:100  },
  MYR: { major:"Ringgit", majorPlural:"Ringgit",  minor:"Sen",     minorPlural:"Sen",      subunit:100  },
  KRW: { major:"Won",     majorPlural:"Won",      minor:"",        minorPlural:"",         subunit:0    },
  SEK: { major:"Krona",   majorPlural:"Kronor",   minor:"Öre",     minorPlural:"Öre",      subunit:100  },
  DKK: { major:"Krone",   majorPlural:"Kroner",   minor:"Øre",     minorPlural:"Øre",      subunit:100  },
};

// ─── PUBLIC CUSTOM FUNCTIONS ────────────────────────────────

/**
 * Converts a number to currency words.
 * Without currency code: "One Thousand Two Hundred Thirty Four And 56/100"
 * With currency code:    "One Thousand Two Hundred Thirty Four Rupees And Fifty Six Paise"
 * @customfunction
 * @param {number} amount          The amount to convert
 * @param {string} [currencyCode]  Optional ISO code e.g. NPR, USD, EUR
 * @returns {string}
 */
export function CY(amount: number, currencyCode?: string): string {
  try {
    if (!isFinite(amount)) return "Invalid input";

    const isNeg   = amount < 0;
    const abs     = Math.abs(amount);
    const intPart = Math.floor(abs);

    // No currency code → plain "And xx/100" format
    if (!currencyCode) {
      const cents = Math.round((abs - intPart) * 100);
      const result = cents > 0
        ? `${_w(intPart)} And ${String(cents).padStart(2, "0")}/100`
        : _w(intPart);
      return isNeg ? `(${result})` : result;
    }

    // With currency code
    const code = currencyCode.toString().toUpperCase().trim();
    const cfg  = CCY[code];
    if (!cfg) return `Unknown code: ${code}. Use =SPELL.CYCODES() to see valid codes.`;

    const minorUnits = cfg.subunit > 0 ? Math.round((abs - intPart) * cfg.subunit) : 0;
    const majorWord  = intPart === 1 ? cfg.major : cfg.majorPlural;
    let result = `${_w(intPart)} ${majorWord}`;

    if (cfg.subunit > 0 && minorUnits > 0) {
      const minorWord = minorUnits === 1 ? cfg.minor : cfg.minorPlural;
      result += ` And ${_w(minorUnits)} ${minorWord}`;
    } else if (cfg.subunit > 0 && minorUnits === 0) {
      result += " Only";
    }

    return isNeg ? `(${result})` : result;
  } catch (e: any) { return "Error: " + e.message; }
}

/**
 * Converts a number to plain words.
 * Decimal part spelled out: 1234.56 → "One Thousand Two Hundred Thirty Four And Fifty Six"
 * Integer only:             1234    → "One Thousand Two Hundred Thirty Four"
 * @customfunction
 * @param {number} number  The number to convert
 * @returns {string}
 */
export function NO(number: number): string {
  try {
    if (!isFinite(number)) return "Invalid input";

    const isNeg   = number < 0;
    const abs     = Math.abs(number);
    const intPart = Math.floor(abs);
    const decPart = Math.round((abs - intPart) * 100);

    let result = _w(intPart);
    if (decPart > 0) result += " And " + _w(decPart);
    return isNeg ? `(${result})` : result;
  } catch (e: any) { return "Error: " + e.message; }
}

/**
 * Converts a number to Nepali local format in English (Lakh/Crore system).
 * e.g. 111234.56 → "One Lakh Eleven Thousand Two Hundred Thirty Four And Fifty Six Paise"
 * @customfunction
 * @param {number} num  The number to convert (max 15 digits)
 * @returns {string}
 */
export function NOLOCAL(num: number): string {
  try {
    if (!isFinite(num)) return "Enter a number";
    if (num === 0) return "Zero";

    const isNeg   = num < 0;
    const abs     = Math.abs(num);
    const numval  = Math.floor(abs);
    const decival = Math.round((abs - numval) * 100);
    if (numval.toString().length > 15) return "Out of range (max 15 digits)";

    const s   = _groupsEn(_groups(_digits(numval)));
    const dec = decival ? _pen(decival) + " Paise" : "";

    const result = _proper(
      [s.sankha,s.nil,s.padma,s.kharab,s.arab,s.crore,
       s.lakh,s.thousand,s.hundred,s.tens,dec]
      .filter(Boolean).join(" ").trim()
    );
    return isNeg ? `(${result})` : result;
  } catch (e: any) { return "Error: " + e.message; }
}

/**
 * Converts a number to Nepali Devanagari script with Rupees label.
 * e.g. 100000 → "एक लाख रुपैयाँ"
 * @customfunction
 * @param {number} num  The number to convert (max 15 digits)
 * @returns {string}
 */
export function NOLOCALU(num: number): string {
  try {
    if (!isFinite(num)) return "Enter a number";
    if (num === 0) return "शून्य रुपैयाँ";

    const isNeg   = num < 0;
    const abs     = Math.abs(num);
    const numval  = Math.floor(abs);
    const decival = Math.round((abs - numval) * 100);
    if (numval.toString().length > 15) return "Out of range (max 15 digits)";

    const s   = _groupsNp(_groups(_digits(numval)));
    const dec = decival ? _zen(decival) + " पैसा" : "";

    const result = _proper(
      [s.sankha,s.nil,s.padma,s.kharab,s.arab,s.crore,
       s.lakh,s.thousand,s.hundred,s.tens,"रुपैयाँ",dec]
      .filter(Boolean).join(" ").trim()
    );
    return isNeg ? `(${result})` : result;
  } catch (e: any) { return "Error: " + e.message; }
}

/**
 * Returns all supported ISO currency codes.
 * @customfunction
 * @returns {string}
 */
export function CYCODES(): string {
  return Object.keys(CCY).join(", ");
}

// ─── CORE: Western scale number → words ─────────────────────

const _O = ["","One","Two","Three","Four","Five","Six","Seven","Eight","Nine",
            "Ten","Eleven","Twelve","Thirteen","Fourteen","Fifteen","Sixteen",
            "Seventeen","Eighteen","Nineteen"];
const _T = ["","","Twenty","Thirty","Forty","Fifty","Sixty","Seventy","Eighty","Ninety"];
const _S = ["","Thousand","Million","Billion","Trillion"];

function _grp(n: number): string {
  if (n === 0) return "";
  let r = "";
  if (n >= 100) { r += _O[Math.floor(n/100)] + " Hundred"; n %= 100; if (n) r += " "; }
  if (n >= 20)  { r += _T[Math.floor(n/10)]; if (n % 10) r += " " + _O[n % 10]; }
  else if (n)   { r += _O[n]; }
  return r;
}

function _w(n: number): string {
  if (n === 0) return "Zero";
  const g: number[] = [];
  let t = Math.floor(Math.abs(n));
  while (t > 0) { g.push(t % 1000); t = Math.floor(t / 1000); }
  return g
    .map((x, i) => x ? _grp(x) + (i > 0 ? " " + _S[i] : "") : "")
    .filter(Boolean).reverse().join(" ");
}

// ─── NEPALI SCALE HELPERS ────────────────────────────────────

function _digits(n: number) {
  const s = n.toString(); const l = s.length;
  const g = (i: number) => l >= i ? parseInt(s[l - i]) : 0;
  return {
    ones:g(1), tens:g(2), hundred:g(3), thousand:g(4), tenThousand:g(5),
    lakh:g(6), tenLakh:g(7), crore:g(8), tenCrore:g(9), arab:g(10),
    tenArab:g(11), kharab:g(12), tenKharab:g(13), padma:g(14), tenPadma:g(15),
    nil:g(16), tenNil:g(17), sankha:g(18), tenSankha:g(19)
  };
}

function _groups(d: ReturnType<typeof _digits>) {
  return {
    tens:     parseInt(`${d.tens}${d.ones}`),
    hundred:  d.hundred,
    thousand: parseInt(`${d.tenThousand}${d.thousand}`),
    lakh:     parseInt(`${d.tenLakh}${d.lakh}`),
    crore:    parseInt(`${d.tenCrore}${d.crore}`),
    arab:     parseInt(`${d.tenArab}${d.arab}`),
    kharab:   parseInt(`${d.tenKharab}${d.kharab}`),
    padma:    parseInt(`${d.tenPadma}${d.padma}`),
    nil:      parseInt(`${d.tenNil}${d.nil}`),
    sankha:   parseInt(`${d.tenSankha}${d.sankha}`)
  };
}

function _pen(n: number): string {
  const num  = Math.abs(n);
  const lt20 = ["One","Two","Three","Four","Five","Six","Seven","Eight","Nine","Ten",
                "Eleven","Twelve","Thirteen","Fourteen","Fifteen","Sixteen","Seventeen",
                "Eighteen","Nineteen","Twenty"];
  const mt20 = ["Twenty","Thirty","Forty","Fifty","Sixty","Seventy","Eighty","Ninety"];
  if (num <= 20 && num > 0) return lt20[num - 1];
  if (num > 20) {
    const last = num % 10;
    return last === 0 ? mt20[Math.floor(num/10) - 2]
                      : mt20[Math.floor(num/10) - 2] + " " + lt20[last - 1];
  }
  return "";
}

function _groupsEn(f: ReturnType<typeof _groups>) {
  const s = (n: number, l: string) => n ? _pen(n) + " " + l : "";
  return {
    tens:     f.tens    ? _pen(f.tens) : "",
    hundred:  s(f.hundred,  "Hundred"),
    thousand: s(f.thousand, "Thousand"),
    lakh:     s(f.lakh,     "Lakh"),
    crore:    s(f.crore,    "Crore"),
    arab:     s(f.arab,     "Arab"),
    kharab:   s(f.kharab,   "Kharab"),
    padma:    s(f.padma,    "Padma"),
    nil:      s(f.nil,      "Nil"),
    sankha:   s(f.sankha,   "Sankha"),
  };
}

function _zen(n: number): string {
  const m: Record<number, string> = {
    0:"शून्य",1:"एक",2:"दुई",3:"तीन",4:"चार",5:"पाँच",6:"छ",7:"सात",8:"आठ",9:"नौ",
    10:"दश",11:"एघार",12:"बाह्र",13:"तेह्र",14:"चौध",15:"पन्ध्र",16:"सोह्र",
    17:"सत्र",18:"अठार",19:"उन्नाइस",20:"बीस",21:"एक्काइस",22:"बाइस",23:"तेइस",
    24:"चौबीस",25:"पच्चीस",26:"छब्बीस",27:"सत्ताइस",28:"अठ्ठाइस",29:"उनन्तीस",
    30:"तीस",31:"एकतीस",32:"बत्तीस",33:"तेत्तीस",34:"चौंतीस",35:"पैंतीस",
    36:"छत्तीस",37:"सैंतीस",38:"अठतीस",39:"उनन्चालीस",40:"चालीस",41:"एकचालीस",
    42:"बयालीस",43:"त्रीचालीस",44:"चवालीस",45:"पैंतालीस",46:"छयालीस",47:"सच्चालीस",
    48:"अठचालीस",49:"उनन्चास",50:"पचास",51:"एकाउन्न",52:"बाउन्न",53:"त्रीपन्न",
    54:"चउन्न",55:"पचपन्न",56:"छपन्न",57:"सन्ताउन्न",58:"अन्ठाउन्न",59:"उनन्साठी",
    60:"साठी",61:"एकसट्ठी",62:"बयसट्ठी",63:"त्रीसट्ठी",64:"चौंसट्ठी",65:"पैंसट्ठी",
    66:"छयसट्ठी",67:"सतसट्ठी",68:"अठसट्ठी",69:"उनन्सत्तरी",70:"सत्तरी",71:"एकहत्तर",
    72:"बयहत्तर",73:"त्रीहत्तर",74:"चौहत्तर",75:"पचहत्तर",76:"छयहत्तर",77:"सतहत्तर",
    78:"अठहत्तर",79:"उनान्असी",80:"असी",81:"एकासी",82:"बयासी",83:"त्रीयासी",
    84:"चौरासी",85:"पचासी",86:"छयासी",87:"सतासी",88:"अठासी",89:"उनान्नब्बे",
    90:"नब्बे",91:"एकानब्बे",92:"बयानब्बे",93:"त्रीयानब्बे",94:"चौरानब्बे",
    95:"पन्चानब्बे",96:"छयानब्बे",97:"सन्तानब्बे",98:"अन्ठानब्बे",99:"उनान्सय"
  };
  return m[Math.abs(n)] ?? "";
}

function _groupsNp(f: ReturnType<typeof _groups>) {
  const s = (n: number, l: string) => n ? _zen(n) + " " + l : "";
  return {
    tens:     f.tens    ? _zen(f.tens) : "",
    hundred:  s(f.hundred,  "सय"),
    thousand: s(f.thousand, "हजार"),
    lakh:     s(f.lakh,     "लाख"),
    crore:    s(f.crore,    "करोड"),
    arab:     s(f.arab,     "अर्ब"),
    kharab:   s(f.kharab,   "खर्ब"),
    padma:    s(f.padma,    "पद्म"),
    nil:      s(f.nil,      "नील"),
    sankha:   s(f.sankha,   "शंख"),
  };
}

function _proper(s: string): string {
  return s.replace(/\w\S*/g, t => t.charAt(0).toUpperCase() + t.substr(1).toLowerCase());
}