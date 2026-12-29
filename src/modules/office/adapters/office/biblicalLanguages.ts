/**
 * 하나복오피스 성서 원어(코이네 헬라어 · 성서 히브리어/아람어 · 아카드어/셈어)
 * 유니코드(NFC) 음가 변환, 발음 부호 조합, 인라인 RTL 격리 및 빈출 프리셋 엔진.
 */

export type BiblicalLanguageId = "greek" | "hebrew" | "akkadian";

export interface BiblicalPreset {
  text: string;
  reading: string;
  meaning: string;
}

export interface BiblicalKey {
  char: string;
  label: string;
  hint?: string;
  combining?: boolean;
}

const GREEK_SINGLE: Record<string, string> = {
  a: "α", b: "β", g: "γ", d: "δ", e: "ε", z: "ζ", i: "ι", k: "κ",
  l: "λ", m: "μ", n: "ν", x: "ξ", o: "ο", p: "π", r: "ρ", s: "σ",
  t: "τ", u: "υ", y: "υ", w: "ω",
  A: "Α", B: "Β", G: "Γ", D: "Δ", E: "Ε", Z: "Ζ", I: "Ι", K: "Κ",
  L: "Λ", M: "Μ", N: "Ν", X: "Ξ", O: "Ο", P: "Π", R: "Ρ", S: "Σ",
  T: "Τ", U: "Υ", Y: "Υ", W: "Ω",
};

const GREEK_DIGRAPHS: [string, string][] = [
  ["TH", "Θ"], ["Th", "Θ"], ["th", "θ"],
  ["PH", "Φ"], ["Ph", "Φ"], ["ph", "φ"],
  ["CH", "Χ"], ["Ch", "Χ"], ["ch", "χ"],
  ["PS", "Ψ"], ["Ps", "Ψ"], ["ps", "ψ"],
  ["KS", "Ξ"], ["Ks", "Ξ"], ["ks", "ξ"],
  ["EE", "Η"], ["Ee", "Η"], ["ee", "η"],
  ["OO", "Ω"], ["Oo", "Ω"], ["oo", "ω"],
  ["RH", "Ῥ"], ["Rh", "Ῥ"], ["rh", "ῥ"],
];

const GREEK_MARKS: Record<string, string> = {
  ")": "\u0313", // smooth breathing
  "(": "\u0314", // rough breathing
  "/": "\u0301", // acute
  "\\": "\u0300", // grave
  "=": "\u0342", // circumflex
  "|": "\u0345", // iota subscript
};

/**
 * 로마자 음가 + 기식/강세 부호 문자열을 NFC 정규화된 코이네 헬라어로 변환한다.
 * 예: "lo/gos" -> "λόγος", "a)ga/ph" -> "ἀγάπη", "e(brai=os" -> "ἑβραῖος"
 */
export function transliterateGreek(input: string): string {
  let out = "";
  let i = 0;
  while (i < input.length) {
    let matched = false;
    for (const [src, dst] of GREEK_DIGRAPHS) {
      if (input.startsWith(src, i)) {
        out += dst;
        i += src.length;
        matched = true;
        break;
      }
    }
    if (matched) continue;
    const ch = input[i];
    if (ch in GREEK_MARKS) {
      out += GREEK_MARKS[ch];
    } else if (ch in GREEK_SINGLE) {
      out += GREEK_SINGLE[ch];
    } else {
      out += ch;
    }
    i += 1;
  }
  // 어말 시그마(σ -> ς) 자동 변환
  return out
    .replace(/σ(?=$|[\s.,;:!?·()[\]{}"'«»—–-])/g, "ς")
    .normalize("NFC");
}

const HEBREW_SINGLE: Record<string, string> = {
  "'": "א", b: "ב", g: "ג", d: "ד", h: "ה", w: "ו", v: "ו", z: "ז",
  t: "ט", y: "י", k: "כ", l: "ל", m: "מ", n: "נ", s: "ס", "`": "ע",
  p: "פ", f: "פ", q: "ק", r: "ר",
  a: "\u05B8", // qamats
  e: "\u05B6", // segol
  i: "\u05B4", // hiriq
  o: "\u05B9", // holam
  u: "\u05BB", // qubuts
};

const HEBREW_DIGRAPHS: [string, string][] = [
  ["sh", "ש\u05C1"],
  ["si", "ש\u05C2\u05B4"],
  ["ts", "צ"],
  ["tz", "צ"],
  ["ch", "ח"],
  ["kh", "ח"],
  ["th", "ת"],
];

const HEBREW_FINALS: Record<string, string> = {
  כ: "ך",
  מ: "ם",
  נ: "ן",
  פ: "ף",
  צ: "ץ",
};

/**
 * 로마자 음가 문자열을 성서 히브리어(어말형 자동 변환 포함)로 변환한다.
 * 예: "shalom" -> "שָׁלוֹם" 계열, "chsd" -> "חסד"
 */
export function transliterateHebrew(input: string): string {
  const lower = input.toLowerCase();
  let out = "";
  let i = 0;
  while (i < lower.length) {
    let matched = false;
    for (const [src, dst] of HEBREW_DIGRAPHS) {
      if (lower.startsWith(src, i)) {
        out += dst;
        i += src.length;
        matched = true;
        break;
      }
    }
    if (matched) continue;
    const ch = lower[i];
    out += HEBREW_SINGLE[ch] ?? input[i];
    i += 1;
  }
  // 어말 자음(כ,מ,נ,פ,צ + 선택적 니쿠드)을 어말형(ך,ם,ן,ף,ץ)으로 변환
  return out
    .replace(/([כמנפצ])([\u0591-\u05C7]*)(?=$|[\s.,;:!?־׃()[\]{}"'-])/g, (_, base: string, marks: string) => {
      return (HEBREW_FINALS[base] ?? base) + marks;
    })
    .normalize("NFC");
}

const AKKADIAN_RULES: [string, string][] = [
  ["SH", "Š"], ["Sh", "Š"], ["sh", "š"],
  ["S^", "Š"], ["s^", "š"],
  ["S.", "Ṣ"], ["s.", "ṣ"],
  ["T.", "Ṭ"], ["t.", "ṭ"],
  ["H.", "Ḫ"], ["h.", "ḫ"],
  ["A-", "Ā"], ["a-", "ā"],
  ["E-", "Ē"], ["e-", "ē"],
  ["I-", "Ī"], ["i-", "ī"],
  ["U-", "Ū"], ["u-", "ū"],
  ["A^", "Â"], ["a^", "â"],
  ["E^", "Ê"], ["e^", "ê"],
  ["I^", "Î"], ["i^", "î"],
  ["U^", "Û"], ["u^", "û"],
  ["'", "ʾ"],
  ["`", "ʿ"],
];

/**
 * 아카드어·고대근동 셈어 학술 음역 기호를 변환한다.
 * 예: "shulmu" -> "šulmu", "h.ursu" -> "ḫursu", "mi-sharu" -> "mīšaru"
 */
export function transliterateAkkadian(input: string): string {
  let out = "";
  let i = 0;
  while (i < input.length) {
    let matched = false;
    for (const [src, dst] of AKKADIAN_RULES) {
      if (input.startsWith(src, i)) {
        out += dst;
        i += src.length;
        matched = true;
        break;
      }
    }
    if (matched) continue;
    out += input[i];
    i += 1;
  }
  return out.normalize("NFC");
}

export function transliterateBiblical(lang: BiblicalLanguageId, input: string): string {
  if (lang === "greek") return transliterateGreek(input);
  if (lang === "hebrew") return transliterateHebrew(input);
  return transliterateAkkadian(input);
}

/**
 * 문서 삽입용 최종 문자열 포맷팅.
 * - NFC 정규화를 보장하고, 히브리어 인라인 삽입 시 선택적으로 Unicode RLI/PDI 격리를 감싼다.
 */
export function formatBiblicalInsert(
  text: string,
  lang: BiblicalLanguageId,
  options?: { isolateRtl?: boolean },
): string {
  const normalized = text.normalize("NFC");
  if (!normalized) return "";
  if (lang === "hebrew" && options?.isolateRtl !== false) {
    return `\u2067${normalized}\u2069`;
  }
  return normalized;
}

export const GREEK_KEYS: readonly BiblicalKey[] = [
  { char: "α", label: "α", hint: "a" }, { char: "β", label: "β", hint: "b" },
  { char: "γ", label: "γ", hint: "g" }, { char: "δ", label: "δ", hint: "d" },
  { char: "ε", label: "ε", hint: "e" }, { char: "ζ", label: "ζ", hint: "z" },
  { char: "η", label: "η", hint: "ee" }, { char: "θ", label: "θ", hint: "th" },
  { char: "ι", label: "ι", hint: "i" }, { char: "κ", label: "κ", hint: "k" },
  { char: "λ", label: "λ", hint: "l" }, { char: "μ", label: "μ", hint: "m" },
  { char: "ν", label: "ν", hint: "n" }, { char: "ξ", label: "ξ", hint: "x" },
  { char: "ο", label: "ο", hint: "o" }, { char: "π", label: "π", hint: "p" },
  { char: "ρ", label: "ρ", hint: "r" }, { char: "σ", label: "σ", hint: "s" },
  { char: "ς", label: "ς", hint: "어말" }, { char: "τ", label: "τ", hint: "t" },
  { char: "υ", label: "υ", hint: "u" }, { char: "φ", label: "φ", hint: "ph" },
  { char: "χ", label: "χ", hint: "ch" }, { char: "ψ", label: "ψ", hint: "ps" },
  { char: "ω", label: "ω", hint: "w" },
];

export const GREEK_DIACRITICS: readonly BiblicalKey[] = [
  { char: "\u0313", label: "◌̓", hint: "연기식 )", combining: true },
  { char: "\u0314", label: "◌̔", hint: "거친기식 (", combining: true },
  { char: "\u0301", label: "◌́", hint: "예음 /", combining: true },
  { char: "\u0300", label: "◌̀", hint: "억음 \\", combining: true },
  { char: "\u0342", label: "◌͂", hint: "곡음 =", combining: true },
  { char: "\u0345", label: "◌ͅ", hint: "이오타 |", combining: true },
];

export const HEBREW_KEYS: readonly BiblicalKey[] = [
  { char: "א", label: "א", hint: "알레프" }, { char: "ב", label: "ב", hint: "베트" },
  { char: "ג", label: "ג", hint: "기멜" }, { char: "ד", label: "ד", hint: "달렛" },
  { char: "ה", label: "ה", hint: "헤" }, { char: "ו", label: "ו", hint: "바브" },
  { char: "ז", label: "ז", hint: "자인" }, { char: "ח", label: "ח", hint: "헤트" },
  { char: "ט", label: "ט", hint: "테트" }, { char: "י", label: "י", hint: "요드" },
  { char: "כ", label: "כ", hint: "카프" }, { char: "ך", label: "ך", hint: "어말" },
  { char: "ל", label: "ל", hint: "라메드" }, { char: "מ", label: "מ", hint: "멤" },
  { char: "ם", label: "ם", hint: "어말" }, { char: "נ", label: "נ", hint: "눈" },
  { char: "ן", label: "ן", hint: "어말" }, { char: "ס", label: "ס", hint: "사멕" },
  { char: "ע", label: "ע", hint: "아인" }, { char: "פ", label: "פ", hint: "페" },
  { char: "ף", label: "ף", hint: "어말" }, { char: "צ", label: "צ", hint: "차데" },
  { char: "ץ", label: "ץ", hint: "어말" }, { char: "ק", label: "ק", hint: "코프" },
  { char: "ר", label: "ר", hint: "레쉬" }, { char: "ש", label: "ש", hint: "쉰/신" },
  { char: "ת", label: "ת", hint: "타브" },
];

export const HEBREW_NIQQUD: readonly BiblicalKey[] = [
  { char: "\u05B8", label: "◌ָ", hint: "카메츠", combining: true },
  { char: "\u05B7", label: "◌ַ", hint: "파타흐", combining: true },
  { char: "\u05B5", label: "◌ֵ", hint: "체레", combining: true },
  { char: "\u05B6", label: "◌ֶ", hint: "세골", combining: true },
  { char: "\u05B4", label: "◌ִ", hint: "히릭", combining: true },
  { char: "\u05B9", label: "◌ֹ", hint: "홀람", combining: true },
  { char: "\u05BB", label: "◌ֻ", hint: "쿠부츠", combining: true },
  { char: "\u05B0", label: "◌ְ", hint: "쉐와", combining: true },
  { char: "\u05BC", label: "◌ּ", hint: "다게쉬", combining: true },
  { char: "\u05C1", label: "◌ׁ", hint: "쉰 점", combining: true },
  { char: "\u05C2", label: "◌ׂ", hint: "신 점", combining: true },
  { char: "־", label: "־", hint: "마카프" },
];

export const AKKADIAN_TRANSLIT_KEYS: readonly BiblicalKey[] = [
  { char: "š", label: "š", hint: "sh" }, { char: "Š", label: "Š", hint: "SH" },
  { char: "ṣ", label: "ṣ", hint: "s." }, { char: "Ṣ", label: "Ṣ", hint: "S." },
  { char: "ṭ", label: "ṭ", hint: "t." }, { char: "Ṭ", label: "Ṭ", hint: "T." },
  { char: "ḫ", label: "ḫ", hint: "h." }, { char: "Ḫ", label: "Ḫ", hint: "H." },
  { char: "ā", label: "ā", hint: "a-" }, { char: "ē", label: "ē", hint: "e-" },
  { char: "ī", label: "ī", hint: "i-" }, { char: "ū", label: "ū", hint: "u-" },
  { char: "â", label: "â", hint: "a^" }, { char: "ê", label: "ê", hint: "e^" },
  { char: "î", label: "î", hint: "i^" }, { char: "û", label: "û", hint: "u^" },
  { char: "ʾ", label: "ʾ", hint: "알레프 '" }, { char: "ʿ", label: "ʿ", hint: "아인 `" },
];

export const AKKADIAN_CUNEIFORM_KEYS: readonly BiblicalKey[] = [
  { char: "𒀭", label: "𒀭", hint: "DINGIR(신)" },
  { char: "𒈗", label: "𒈗", hint: "LUGAL(왕)" },
  { char: "𒂍", label: "𒂍", hint: "É(성전/집)" },
  { char: "𒆠", label: "𒆠", hint: "KI(땅)" },
  { char: "𒀀", label: "𒀀", hint: "A(물/아들)" },
  { char: "𒅗", label: "𒅗", hint: "KA(말씀)" },
  { char: "𒌷", label: "𒌷", hint: "URU(성읍)" },
  { char: "𒌓", label: "𒌓", hint: "UD(날/해)" },
  { char: "𒇽", label: "𒇽", hint: "LÚ(사람)" },
  { char: "𒋗", label: "𒋗", hint: "ŠU(손)" },
];

export const BIBLICAL_PRESETS: Record<BiblicalLanguageId, readonly BiblicalPreset[]> = {
  greek: [
    { text: "λόγος", reading: "로고스", meaning: "말씀" },
    { text: "ἀγάπη", reading: "아가페", meaning: "사랑" },
    { text: "χάρις", reading: "카리스", meaning: "은혜" },
    { text: "εὐαγγέλιον", reading: "유앙겔리온", meaning: "복음" },
    { text: "ἐκκλησία", reading: "에클레시아", meaning: "교회" },
    { text: "πίστις", reading: "피스티스", meaning: "믿음" },
    { text: "κοινωνία", reading: "코이노니아", meaning: "교제" },
    { text: "πνεῦμα", reading: "프뉴마", meaning: "영·성령" },
    { text: "βασιλεία", reading: "바실레이아", meaning: "하나님 나라" },
    { text: "σωτηρία", reading: "소테리아", meaning: "구원" },
  ],
  hebrew: [
    { text: "חֶסֶד", reading: "헤세드", meaning: "인애·변함없는 사랑" },
    { text: "שָׁלוֹם", reading: "샬롬", meaning: "평강·온전함" },
    { text: "יְהוָה", reading: "야훼", meaning: "여호와" },
    { text: "אֱלֹהִים", reading: "엘로힘", meaning: "하나님" },
    { text: "בְּרֵאשִׁית", reading: "베레쉬트", meaning: "태초에" },
    { text: "תּוֹרָה", reading: "토라", meaning: "율법·가르침" },
    { text: "בְּרִית", reading: "베리트", meaning: "언약" },
    { text: "צְדָקָה", reading: "체다카", meaning: "의·공의" },
    { text: "אָמֵן", reading: "아멘", meaning: "진실로" },
    { text: "מָשִׁיחַ", reading: "마쉬아흐", meaning: "메시아" },
    { text: "מָרָנָתָא", reading: "마라나타(아람어)", meaning: "주여 오시옵소서" },
  ],
  akkadian: [
    { text: "šulmu", reading: "슐무", meaning: "평안·안녕" },
    { text: "šarru", reading: "샤루", meaning: "왕" },
    { text: "ilu", reading: "일루", meaning: "신" },
    { text: "bēlu", reading: "벨루", meaning: "주인·주" },
    { text: "adê", reading: "아데", meaning: "언약·조약" },
    { text: "kittu", reading: "키투", meaning: "진리·정의" },
    { text: "mīšaru", reading: "미샤루", meaning: "공의" },
    { text: "𒀭", reading: "DINGIR", meaning: "신(쐐기문자)" },
    { text: "𒈗", reading: "LUGAL", meaning: "왕(쐐기문자)" },
    { text: "𒂍", reading: "É", meaning: "성전·집(쐐기문자)" },
  ],
};
