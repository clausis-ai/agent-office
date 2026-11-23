// A small Excel number format reader for level 1.5 workbook images: sections
// (positive;negative;zero;text), quoted text, thousands separators, scaling
// commas (`#,##0,"k"`), decimals, percent, `[$€-x]` currency tags, padding
// (`_)`) and fill (`*`) characters, and dates. It shows a cached value the
// way Excel would in en-US conventions; it is a preview, not a full engine.

const EPOCH = Date.UTC(1899, 11, 30);
const MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];

function splitSections(fmt: string): string[] {
  const out: string[] = [];
  let cur = "";
  let quoted = false;
  for (let i = 0; i < fmt.length; i++) {
    const ch = fmt[i]!;
    if (ch === '"') quoted = !quoted;
    if (ch === "\\" && !quoted) {
      cur += ch + (fmt[++i] ?? "");
      continue;
    }
    if (ch === ";" && !quoted) {
      out.push(cur);
      cur = "";
      continue;
    }
    cur += ch;
  }
  out.push(cur);
  return out;
}

function formatDate(serial: number, code: string): string {
  const d = new Date(EPOCH + Math.round(serial * 86_400_000));
  const y = d.getUTCFullYear();
  const m = d.getUTCMonth();
  const day = d.getUTCDate();
  const pad = (n: number) => String(n).padStart(2, "0");
  return code
    .replace(/"([^"]*)"/g, "$1")
    .replace(/\\(.)/g, "$1")
    .replace(/yyyy|yy|mmmm|mmm|mm|m|dddd|ddd|dd|d|hh|h|ss|s/gi, (t) => {
      const l = t.toLowerCase();
      if (l === "yyyy") return String(y);
      if (l === "yy") return pad(y % 100);
      if (l === "mmmm" || l === "mmm") return MONTHS[m]!;
      if (l === "mm") return pad(m + 1);
      if (l === "m") return String(m + 1);
      if (l === "dddd" || l === "ddd") return ["Sun", "Mon", "Tue", "Wed", "Thu", "Fri", "Sat"][d.getUTCDay()]!;
      if (l === "dd") return pad(day);
      if (l === "d") return String(day);
      if (l === "hh" || l === "h") return pad(d.getUTCHours());
      return pad(d.getUTCSeconds());
    });
}

function group(int: string): string {
  return int.replace(/\B(?=(\d{3})+(?!\d))/g, ",");
}

/** A cached number as Excel shows it in `fmt`. */
export function formatNumber(value: number, fmt: string): string {
  if (!fmt || /^general$/i.test(fmt)) {
    if (Number.isInteger(value)) return String(value);
    return String(Number(value.toPrecision(10)));
  }
  const sections = splitSections(fmt);
  let section = sections[0]!;
  let v = value;
  if (value < 0 && sections.length > 1) {
    section = sections[1]!;
    v = -value;
  } else if (value === 0 && sections.length > 2) section = sections[2]!;
  // Colours and conditions in brackets, except a currency tag, which shows its symbol.
  section = section.replace(/\[\$([^\]-]*)(?:-[^\]]*)?\]/g, '"$1"').replace(/\[[^\]]*\]/g, "");
  // Padding (`_x`) leaves a space; fill (`*x`) is dropped.
  section = section.replace(/_./g, " ").replace(/\*./g, "");
  const code = section.replace(/"[^"]*"|\\./g, "");
  if (/[ymdhs]/i.test(code) && !/[0#]/.test(code)) return formatDate(value, section);
  if (!/[0#?]/.test(code)) return section.replace(/"([^"]*)"/g, "$1").replace(/\\(.)/g, "$1").replace(/@/g, String(value));
  if (code.includes("%")) v *= 100;
  // Trailing commas after the last digit placeholder scale by 1000 each.
  const scale = /[0#?](,+)(?![0#?])/.exec(code)?.[1]?.length ?? 0;
  v /= 1000 ** scale;
  const decimals = /\.([0#?]+)/.exec(code)?.[1]?.length ?? 0;
  const fixed = Math.abs(v).toFixed(decimals);
  const [int, frac] = fixed.split(".");
  const digits = (/,[0#?]/.test(code) ? group(int!) : int!) + (frac ? `.${frac}` : "");
  // Replace the first run of digit placeholders with the number; keep the literals around it.
  let done = false;
  const out = section.replace(/"([^"]*)"|\\(.)|([#0?,.]+)/g, (_m, q: string | undefined, esc: string | undefined, num: string | undefined) => {
    if (q !== undefined) return q;
    if (esc !== undefined) return esc;
    if (done || !num || !/[#0?]/.test(num)) return num === "," || num === "." ? "" : (num ?? "");
    done = true;
    return digits;
  });
  const sign = value < 0 && sections.length === 1 && Number(fixed) !== 0 ? "-" : "";
  return (sign + out).trim();
}
