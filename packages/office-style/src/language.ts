// Language of a text by stopword counts. Deterministic and small: it tells
// apart the languages below when the text has at least 30 words and one
// language clearly leads. Anything else is "not sure" (null), and the caller
// keeps the language the file declares.

const STOPWORDS: Record<string, readonly string[]> = {
  en: ["the", "and", "of", "to", "in", "is", "that", "for", "with", "on", "are", "this", "be", "we", "you", "our", "it", "by", "will", "from", "as", "at", "or", "an", "not"],
  de: ["der", "die", "und", "das", "ist", "nicht", "mit", "den", "von", "zu", "ein", "eine", "für", "auf", "wir", "sie", "dem", "des", "im", "auch", "werden", "wird", "bei", "oder"],
  fr: ["le", "la", "les", "et", "des", "est", "une", "un", "du", "pour", "que", "dans", "en", "pas", "nous", "vous", "sur", "avec", "par", "au", "sont", "ce", "qui"],
  es: ["el", "la", "los", "las", "y", "de", "que", "en", "es", "un", "una", "por", "con", "para", "del", "se", "no", "al", "lo", "como", "más", "su"],
  it: ["il", "la", "di", "che", "e", "è", "per", "un", "una", "non", "con", "del", "della", "sono", "gli", "le", "nel", "alla", "anche", "come"],
  nl: ["de", "het", "een", "en", "van", "is", "dat", "op", "te", "voor", "met", "niet", "zijn", "wij", "u", "ook", "aan", "bij", "worden", "naar"],
  pt: ["o", "a", "os", "as", "e", "de", "que", "em", "um", "uma", "para", "com", "não", "do", "da", "dos", "por", "se", "mais", "são"],
  hu: ["a", "az", "és", "hogy", "nem", "is", "egy", "van", "meg", "ez", "mint", "csak", "már", "vagy", "kell", "lesz", "volt", "szerint", "pedig", "ezt"],
  pl: ["i", "w", "na", "nie", "się", "jest", "do", "że", "z", "to", "o", "jak", "dla", "przez", "są", "od", "po", "oraz", "ale", "lub"],
  cs: ["a", "v", "se", "na", "je", "že", "s", "z", "do", "to", "o", "jsou", "pro", "k", "jak", "ale", "by", "od", "nebo", "také"],
};

const SETS = Object.fromEntries(Object.entries(STOPWORDS).map(([k, v]) => [k, new Set(v)]));

/** Lower-case word tokens. */
export function wordTokens(text: string): string[] {
  return (text.toLowerCase().match(/\p{L}[\p{L}\p{M}'’-]*/gu) ?? []).map((w) => w.replace(/[’]/g, "'"));
}

/** ISO 639-1 code of the text's language, or null when the text is short or no language leads clearly. */
export function detectLanguage(text: string): string | null {
  const words = wordTokens(text);
  if (words.length < 30) return null;
  const scores = Object.entries(SETS)
    .map(([lang, set]) => [lang, words.filter((w) => set.has(w)).length] as const)
    .sort((a, b) => b[1] - a[1] || a[0].localeCompare(b[0]));
  const [best, second] = scores;
  if (!best || best[1] < words.length * 0.08) return null;
  if (second && best[1] < second[1] * 1.5) return null;
  return best[0];
}

/** The primary subtag of a BCP 47 tag, lower case. */
export const primaryLang = (tag: string | null | undefined) => (tag ? tag.split(/[-_]/)[0]!.toLowerCase() : null);
