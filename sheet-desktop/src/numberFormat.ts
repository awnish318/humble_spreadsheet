// Excel-compatible number format formatter (core custom format subset).
// Supports sections, conditions, colors, text/date/time tokens, percent,
// scientific notation, thousands separators, scaling commas and simple fractions.

const MONTHS = ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"];
const MONTHS_SHORT = MONTHS.map((m) => m.slice(0, 3));
const WEEKDAYS = ["Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"];

type NumToken =
  | { t: "lit"; v: string }
  | { t: "ph"; v: string }
  | { t: "punct"; v: string }
  | { t: "at"; v: string }
  | { t: "elapsed"; v: "h" | "m" | "s" };

function splitSections(code: string): string[] {
  const out: string[] = [];
  let cur = "";
  let quote = false;
  let bracket = false;
  for (let i = 0; i < code.length; i++) {
    const ch = code[i];
    if (quote) {
      cur += ch;
      if (ch === '"') quote = false;
      continue;
    }
    if (bracket) {
      cur += ch;
      if (ch === "]") bracket = false;
      continue;
    }
    if (ch === "\\") {
      cur += ch + (code[i + 1] ?? "");
      i++;
      continue;
    }
    if (ch === '"') {
      quote = true;
      cur += ch;
      continue;
    }
    if (ch === "[") {
      bracket = true;
      cur += ch;
      continue;
    }
    if (ch === ";") {
      out.push(cur);
      cur = "";
      continue;
    }
    cur += ch;
  }
  out.push(cur);
  return out;
}

type Cond = { op: "<" | "<=" | ">" | ">=" | "=" | "<>"; n: number };

type BracketResult =
  | { kind: "color" }
  | { kind: "condition"; cond: Cond }
  | { kind: "elapsed"; token: "h" | "m" | "s" }
  | { kind: "currency"; text: string }
  | { kind: "locale" }
  | { kind: "ignore" };

function parseBracket(raw: string): BracketResult {
  const b = raw.trim();
  const lower = b.toLowerCase();
  if (/^(black|white|red|green|blue|yellow|magenta|cyan)$/.test(lower)) return { kind: "color" };
  const cond = b.match(/^(<=|>=|<>|=|<|>)\s*(-?(?:\d+\.?\d*|\.\d+))$/);
  if (cond) return { kind: "condition", cond: { op: cond[1] as Cond["op"], n: Number(cond[2]) } };
  if (/^h+$/i.test(b)) return { kind: "elapsed", token: "h" };
  if (/^m+$/i.test(b)) return { kind: "elapsed", token: "m" };
  if (/^s+$/i.test(b)) return { kind: "elapsed", token: "s" };
  if (b.startsWith("$")) {
    const dash = b.indexOf("-");
    const symbol = dash > 1 ? b.slice(1, dash) : "";
    return { kind: "currency", text: symbol };
  }
  if (b.startsWith("-") || /^[A-Za-z0-9]/.test(b)) return { kind: "locale" };
  return { kind: "ignore" };
}

function extractConditions(section: string): Cond[] {
  const conds: Cond[] = [];
  let i = 0;
  let quote = false;
  while (i < section.length) {
    const ch = section[i];
    if (quote) {
      if (ch === '"') quote = false;
      i++;
      continue;
    }
    if (ch === '"') { quote = true; i++; continue; }
    if (ch === "\\") { i += 2; continue; }
    if (ch === "[") {
      const end = section.indexOf("]", i + 1);
      if (end < 0) break;
      const parsed = parseBracket(section.slice(i + 1, end));
      if (parsed.kind === "condition") conds.push(parsed.cond);
      i = end + 1;
      continue;
    }
    i++;
  }
  return conds;
}

function conditionsMatch(conds: Cond[], value: number): boolean {
  for (const c of conds) {
    switch (c.op) {
      case "<": if (!(value < c.n)) return false; break;
      case "<=": if (!(value <= c.n)) return false; break;
      case ">": if (!(value > c.n)) return false; break;
      case ">=": if (!(value >= c.n)) return false; break;
      case "=": if (!(value === c.n)) return false; break;
      case "<>": if (!(value !== c.n)) return false; break;
    }
  }
  return true;
}

function stripBrackets(section: string): { cleaned: string; percentCount: number } {
  let out = "";
  let quote = false;
  let i = 0;
  let percentCount = 0;
  while (i < section.length) {
    const ch = section[i];
    if (quote) {
      if (ch === '"') quote = false;
      else out += `\uE000${ch}`;
      i++;
      continue;
    }
    if (ch === '"') { quote = true; i++; continue; }
    if (ch === "\\") {
      const next = section[i + 1] ?? "";
      // Escape a literal character; mark it safely via private-use sentinel.
      out += `\uE000${next}`;
      i += 2;
      continue;
    }
    if (ch === "_") {
      // Excel width placeholder: equivalent to a space.
      out += " ";
      i += 2;
      continue;
    }
    if (ch === "*") {
      // Fill character: ignore repeat directive.
      i += 2;
      continue;
    }
    if (ch === "[") {
      const end = section.indexOf("]", i + 1);
      if (end < 0) { i++; continue; }
      const parsed = parseBracket(section.slice(i + 1, end));
      if (parsed.kind === "currency") out += `\uE000${parsed.text}`;
      else if (parsed.kind === "elapsed") out += `\uE002${parsed.token}`;
      i = end + 1;
      continue;
    }
    if (ch === "%") percentCount++;
    out += ch;
    i++;
  }
  return { cleaned: out, percentCount };
}

function decodeLiterals(s: string): string {
  let out = "";
  for (let i = 0; i < s.length; i++) {
    if (s[i] === "\uE000") {
      if (s[i + 1] === "\uE000") { out += "\\"; i++; }
      else if (s[i + 1] !== undefined) { out += s[i + 1]; i++; }
    } else if (s[i] === "\uE002") {
      i++; // elapsed token marker, ignore in literal output
    } else {
      out += s[i];
    }
  }
  return out;
}

function tokenizeFormat(s: string): NumToken[] {
  const tokens: NumToken[] = [];
  let i = 0;
  while (i < s.length) {
    const ch = s[i];
    if (ch === "\uE000") {
      tokens.push({ t: "lit", v: s[i + 1] ?? "" });
      i += 2;
      continue;
    }
    if (ch === "\uE002") {
      const kind = s[i + 1] === "h" ? "h" : s[i + 1] === "m" ? "m" : "s";
      tokens.push({ t: "elapsed", v: kind });
      i += 2;
      continue;
    }
    if ("0#?".includes(ch)) { tokens.push({ t: "ph", v: ch }); i++; continue; }
    if (".,/%".includes(ch) || ch === " ") { tokens.push({ t: "punct", v: ch }); i++; continue; }
    if (ch === "@") { tokens.push({ t: "at", v: ch }); i++; continue; }
    tokens.push({ t: "lit", v: ch });
    i++;
  }
  return tokens;
}

function sectionHasDateTokens(s: string): boolean {
  // Remove literal markers/quotes before checking.
  let i = 0;
  let bracket = false;
  let quote = false;
  let hasDateLetter = false;
  let hasNumeric = false;
  while (i < s.length) {
    const ch = s[i];
    if (quote) {
      if (ch === '"') quote = false;
      i++;
      continue;
    }
    if (ch === '"') { quote = true; i++; continue; }
    if (ch === "\uE000") { i += 2; continue; }
    if (ch === "\uE002") { return true; }
    if (ch === "[") { bracket = true; i++; continue; }
    if (ch === "]") { bracket = false; i++; continue; }
    if (bracket) { i++; continue; }
    if ("0#?".includes(ch)) hasNumeric = true;
    if (/[ydhs]/i.test(ch)) hasDateLetter = true;
    if (/[ap]/i.test(ch) && s.slice(i).match(/^am\/pm/i)) hasDateLetter = true;
    i++;
  }
  if (hasDateLetter) return true;
  if (!hasNumeric && /[m]/i.test(s) && !s.includes("0")) return true;
  return false;
}

function excelSerialToParts(serial: number): { y: number; m: number; d: number; frac: number } | null {
  if (!Number.isFinite(serial) || serial < 0) return null;
  const days = Math.floor(serial);
  const frac = serial - days;
  // Excel's 1900 date system includes the non-existent 1900-02-29 at serial 60.
  let ms = Date.UTC(1899, 11, 30) + days * 86400000;
  if (days < 60) ms += 86400000;
  const dt = new Date(ms);
  if (!Number.isFinite(dt.getTime())) return null;
  return { y: dt.getUTCFullYear(), m: dt.getUTCMonth() + 1, d: dt.getUTCDate(), frac };
}

function formatDateSection(serial: number, cleaned: string): string {
  const parts = excelSerialToParts(serial);
  if (!parts) return "########";
  const dt = new Date(Date.UTC(parts.y, parts.m - 1, parts.d));
  const weekday = dt.getUTCDay();
  const totalSeconds = Math.round(parts.frac * 86400);
  let hours = Math.floor(totalSeconds / 3600);
  const minutes = Math.floor((totalSeconds % 3600) / 60);
  const seconds = totalSeconds % 60;

  // Normalize into tokens with AM/PM recognized as a unit and elapsed tokens marked.
  const rawTokens: Array<{ t: "lit"; v: string } | { t: "pat"; v: string }> = [];
  let i = 0;
  while (i < cleaned.length) {
    const ch = cleaned[i];
    if (ch === "\uE002") {
      rawTokens.push({ t: "pat", v: `[${cleaned[i + 1] ?? "h"}]` });
      i += 2;
      continue;
    }
    if (ch === "\uE000") {
      rawTokens.push({ t: "lit", v: cleaned[i + 1] ?? "" });
      i += 2;
      continue;
    }
    if (/am\/pm/i.test(cleaned.slice(i, i + 5))) {
      rawTokens.push({ t: "pat", v: "AM/PM" });
      i += 5;
      continue;
    }
    if (/a\/p/i.test(cleaned.slice(i, i + 3))) {
      rawTokens.push({ t: "pat", v: "A/P" });
      i += 3;
      continue;
    }
    if (/[ymdhs]/i.test(ch)) {
      rawTokens.push({ t: "pat", v: ch });
    } else {
      rawTokens.push({ t: "lit", v: ch });
    }
    i++;
  }

  // Group consecutive same pattern letters (case-insensitive).
  const grouped: Array<{ t: "lit"; v: string } | { t: "pat"; v: string } | { t: "elapsed"; v: string }> = [];
  for (let k = 0; k < rawTokens.length; k++) {
    const tok = rawTokens[k];
    if (tok.t === "lit") { grouped.push(tok); continue; }
    const v = tok.v;
    if (v.startsWith("[")) { grouped.push({ t: "elapsed", v: v[1].toLowerCase() }); continue; }
    if (v === "AM/PM" || v === "A/P") { grouped.push({ t: "pat", v }); continue; }
    const lower = v.toLowerCase();
    let len = 1;
    while (k + 1 < rawTokens.length && rawTokens[k + 1].t === "pat") {
      const nv = (rawTokens[k + 1] as { t: "pat"; v: string }).v;
      if (nv.toLowerCase() === lower && nv.length === 1) { len++; k++; }
      else if (nv.toLowerCase() === lower && nv === nv.toLowerCase() && nv.length === 1) { len++; k++; }
      else break;
    }
    grouped.push({ t: "pat", v: v.toLowerCase().repeat(len) });
  }

  const use12h = grouped.some((g) => g.t === "pat" && (g.v === "AM/PM" || g.v === "A/P"));
  let out = "";
  for (let k = 0; k < grouped.length; k++) {
    const g = grouped[k];
    if (g.t === "lit") { out += g.v; continue; }
    if (g.t === "elapsed") {
      if (g.v === "h") {
        const hh = Math.floor((serial - Math.floor(serial)) * 24) + Math.floor(serial) * 24;
        out += String(hh).padStart(2, "0");
      } else if (g.v === "m") {
        const totalMin = Math.round((serial - Math.floor(serial)) * 1440) + Math.floor(serial) * 1440;
        out += String(totalMin).padStart(2, "0");
      } else {
        const totalSec = Math.round((serial - Math.floor(serial)) * 86400) + Math.floor(serial) * 86400;
        out += String(totalSec).padStart(2, "0");
      }
      continue;
    }
    const tok = g.v;
    if (tok === "AM/PM" || tok === "A/P") {
      const isPm = hours >= 12;
      out += tok === "A/P" ? (isPm ? "P" : "A") : (isPm ? "PM" : "AM");
      continue;
    }
    if (tok.startsWith("y")) {
      const yyyy = String(parts.y).padStart(4, "0");
      out += tok.length <= 2 ? yyyy.slice(-2) : yyyy;
      continue;
    }
    if (tok.startsWith("d")) {
      if (tok.length >= 4) out += WEEKDAYS[weekday];
      else if (tok.length === 3) out += WEEKDAYS[weekday].slice(0, 3);
      else if (tok.length === 2) out += String(parts.d).padStart(2, "0");
      else out += String(parts.d);
      continue;
    }
    if (tok.startsWith("h")) {
      let h = hours;
      if (use12h) { h = h % 12; if (h === 0) h = 12; }
      out += tok.length >= 2 ? String(h).padStart(2, "0") : String(h);
      continue;
    }
    if (tok.startsWith("s")) {
      out += tok.length >= 2 ? String(seconds).padStart(2, "0") : String(seconds);
      continue;
    }
    if (tok.startsWith("m")) {
      // Determine if this m token represents minutes: adjacent to h or s (ignoring ':' separators).
      let prev: (typeof grouped)[number] | undefined;
      for (let p = k - 1; p >= 0; p--) {
        const g2 = grouped[p];
        if (g2.t === "lit" && (g2.v === ":" || g2.v === " ")) continue;
        prev = g2;
        break;
      }
      let next: (typeof grouped)[number] | undefined;
      for (let n = k + 1; n < grouped.length; n++) {
        const g2 = grouped[n];
        if (g2.t === "lit" && (g2.v === ":" || g2.v === " ")) continue;
        next = g2;
        break;
      }
      const isHour = !!prev && prev.t === "pat" && prev.v.startsWith("h");
      const isSec = !!next && next.t === "pat" && next.v.startsWith("s");
      const isMinute = tok.length <= 2 && (isHour || isSec);
      if (isMinute) {
        out += tok.length >= 2 ? String(minutes).padStart(2, "0") : String(minutes);
      } else if (tok.length >= 4) out += MONTHS[parts.m - 1];
      else if (tok.length === 3) out += MONTHS_SHORT[parts.m - 1];
      else if (tok.length === 2) out += String(parts.m).padStart(2, "0");
      else out += String(parts.m);
      continue;
    }
    out += tok;
  }
  return out;
}

function roundFixed(value: number, decimals: number): { int: string; frac: string } {
  const rounded = value.toFixed(Math.max(0, Math.min(15, decimals)));
  const [intPart, fracPart = ""] = rounded.split(".");
  return { int: intPart, frac: fracPart };
}

function formatFraction(value: number, pattern: string): string {
  // Supports simple patterns such as "# ?/?" and "# ??/??" and mixed numbers.
  const slash = pattern.indexOf("/");
  if (slash < 0) return String(value);
  const left = pattern.slice(0, slash);
  const right = pattern.slice(slash + 1);
  const hasMixed = left.includes(" ");
  const denomSlots = (right.match(/[0#?]/g) || []).length || 1;
  const maxDen = Math.min(99, Math.pow(10, denomSlots) - 1);
  const sign = value < 0 ? "-" : "";
  const abs = Math.abs(value);
  let whole = Math.floor(abs);
  let frac = abs - whole;
  if (!hasMixed) { frac = abs; whole = 0; }
  let bestN = 0;
  let bestD = 1;
  let bestErr = Infinity;
  for (let d = 1; d <= Math.max(1, maxDen); d++) {
    const n = Math.round(frac * d);
    const err = Math.abs(frac - n / d);
    if (err < bestErr - 1e-12) { bestErr = err; bestN = n; bestD = d; }
    if (bestErr < 1e-10) break;
  }
  const gcd = (a: number, b: number): number => (b === 0 ? a : gcd(b, a % b));
  const g = gcd(bestN, bestD) || 1;
  const n = bestN / g;
  const d = bestD / g;
  if (hasMixed) {
    return n === 0 ? `${sign}${whole}` : `${sign}${whole > 0 ? `${whole} ` : ""}${n}/${d}`;
  }
  return `${sign}${bestN === 0 ? "0" : `${n}/${d}`}`;
}

function formatNumericSection(absValue: number, section: string, percentCount: number): string {
  const tokens = tokenizeFormat(section);
  const firstPh = tokens.findIndex((t) => t.t === "ph");
  if (firstPh < 0) {
    // No digit placeholders: literal-only section (e.g. "-" for zero).
    return decodeLiterals(tokens.map((t) => (t.t === "lit" || t.t === "punct" ? t.v : t.t === "ph" ? t.v : "")).join(""));
  }
  let lastPh = -1;
  for (let i = tokens.length - 1; i >= 0; i--) {
    if (tokens[i].t === "ph") { lastPh = i; break; }
  }
  // Expand numeric skeleton through trailing exponent digits (E+00).
  let end = lastPh;
  for (let i = lastPh + 1; i < tokens.length; i++) {
    const tok = tokens[i];
    if (tok.t === "ph") { end = i; continue; }
    if (tok.t === "punct" && (tok.v === "." || tok.v === "," || tok.v === "/")) { end = i; continue; }
    if (tok.t === "lit" && /^[eE]$/.test(tok.v)) {
      // include exponent marker and following + / - and placeholders
      let j = i + 1;
      let sawSign = false;
      while (j < tokens.length) {
        const nt = tokens[j];
        if (nt.t === "lit" && (nt.v === "+" || nt.v === "-") && !sawSign) { sawSign = true; j++; continue; }
        if (nt.t === "ph" && (nt.v === "0" || nt.v === "#" || nt.v === "?")) { end = j; j++; continue; }
        break;
      }
      if (end > i) { i = end; continue; }
    }
    break;
  }
  // Literal characters that are part of the skeleton between placeholders (e.g. exponent sign,
  // slash or literals like currency between digits are rare).
  let start = firstPh;
  if (start > 0 && tokens[start - 1].t === "punct" && tokens[start - 1].v === ".") start--;
  const skeletonTokens = tokens.slice(start, end + 1);
  const skeleton = skeletonTokens.map((t) => {
    if (t.t === "ph") return t.v;
    if (t.t === "punct") return t.v;
    if (t.t === "lit") return t.v;
    return "";
  }).join("");

  const prefix = decodeLiterals(tokens.slice(0, start).map((t) => (t.t === "lit" || t.t === "punct" || t.t === "ph" ? t.v : t.t === "at" ? "@" : "")).join(""));
  const suffixTokens = tokens.slice(end + 1);
  const suffix = decodeLiterals(suffixTokens.map((t) => {
    if (t.t === "lit" || t.t === "punct" || t.t === "ph") return t.v;
    if (t.t === "at") return "@";
    return "";
  }).join(""));

  const value = absValue * Math.pow(100, percentCount);
  let numeric = "";

  if (/[eE][+-]?[0#?]+/.test(skeleton)) {
    const m = skeleton.match(/^(.*?)[eE]([+-]?)([0#?]+)$/)!;
    const mantissaPattern = m[1];
    const expSign = m[2];
    const expPattern = m[3];
    const dot = mantissaPattern.indexOf(".");
    const decimals = dot >= 0 ? (mantissaPattern.slice(dot + 1).match(/[0#?]/g) || []).length : 0;
    let exp = value === 0 ? 0 : Math.floor(Math.log10(value));
    let mantissa = value === 0 ? 0 : value / Math.pow(10, exp);
    let fixed = mantissa.toFixed(decimals);
    if (Number(fixed) >= 10) {
      exp += 1;
      mantissa /= 10;
      fixed = mantissa.toFixed(decimals);
    }
    const expDigits = Math.abs(exp).toString().padStart((expPattern.match(/[0#?]/g) || []).length, "0");
    const expSignOut = exp < 0 ? "-" : (expSign === "+" ? "+" : "");
    numeric = `${fixed}E${expSignOut}${expDigits}`;
    return `${prefix}${numeric}${suffix}`;
  }

  if (skeleton.includes("/")) {
    const fracOut = formatFraction(value, skeleton);
    return `${prefix}${fracOut}${suffix}`;
  }

  // Count scaling commas at the end of the numeric skeleton. Commas may follow
  // the decimal placeholders too (for example `#,##0.0,,"M"` or `0.0,,`).
  let scalingCommas = 0;
  let numericSkeleton = skeleton;
  const trailingCommas = numericSkeleton.match(/,+$/);
  if (trailingCommas) {
    scalingCommas = trailingCommas[0].length;
    numericSkeleton = numericSkeleton.slice(0, numericSkeleton.length - scalingCommas);
  }
  const scaledValue = value / Math.pow(1000, scalingCommas);

  // Split optional decimal portion.
  const dotIdx = numericSkeleton.indexOf(".");
  const intPattern = dotIdx >= 0 ? numericSkeleton.slice(0, dotIdx) : numericSkeleton;
  const decPattern = dotIdx >= 0 ? numericSkeleton.slice(dotIdx + 1) : "";
  const grouping = intPattern.includes(",");
  const intSlots = (intPattern.match(/[0#?]/g) || []).length;
  const minInt = (intPattern.match(/0/g) || []).length;
  const decSlots = (decPattern.match(/[0#?]/g) || []).length;
  const fixed = roundFixed(scaledValue, decSlots);
  let intStr = fixed.int;
  if (intStr === "0" && minInt === 0 && decSlots > 0 && scaledValue < 1) intStr = "";
  if (minInt > 0) intStr = intStr.padStart(minInt, "0");
  if (intStr.length === 0 && minInt > 0) intStr = "0".repeat(minInt);
  if (intSlots === 0 && scaledValue < 1) intStr = "";
  if (grouping && intStr.length > 0) {
    intStr = intStr.replace(/\B(?=(\d{3})+(?!\d))/g, ",");
  }
  // Remove excess integer zeros if pattern has fewer placeholders than formatted number (only leading).
  if (intSlots > 0 && intStr.replace(/,/g, "").length > intSlots) {
    // Keep all significant digits (Excel expands rather than truncates).
  }

  let fracStr = "";
  if (decSlots > 0) {
    const rawFrac = fixed.frac.padEnd(decSlots, "0").slice(0, decSlots);
    // Determine trailing trimming for # and ? slots.
    let last = decSlots;
    while (last > 0 && decPattern[last - 1] !== "0" && rawFrac[last - 1] === "0") last--;
    for (let j = 0; j < last; j++) {
      const p = decPattern[j];
      const digit = rawFrac[j] ?? "0";
      if (p === "?") fracStr += digit === "0" ? " " : digit;
      else if (p === "#" && digit === "0" && j >= last) fracStr += "";
      else fracStr += digit;
    }
    // '?' slots keep spaces to align columns.
    if (fracStr.length === 0 && (decPattern.includes("0"))) fracStr = rawFrac.replace(/[0#?]/g, "0");
  }
  numeric = intStr + (decSlots > 0 ? `.${fracStr}` : "");
  // If decimal pattern is all #/? and fraction became empty, omit decimal point.
  if (decSlots > 0 && fracStr === "" && !decPattern.includes("0")) numeric = intStr;
  return `${prefix}${numeric}${suffix}`;
}

export function formatExcelNumber(value: number, code: string): string {
  if (!Number.isFinite(value)) return String(value);
  const rawCode = (code ?? "").trim();
  if (!rawCode || /^general$/i.test(rawCode)) {
    if (Number.isInteger(value)) return String(value);
    return String(Number(value.toPrecision(12)));
  }
  if (rawCode === "@") return String(value);
  const sections = splitSections(rawCode).map((s) => s.trim());
  let chosen = sections[0] ?? "";
  let useAbs = false;
  let matchedCondition = false;

  const sectionConds = sections.map(extractConditions);
  const hasAnyCond = sectionConds.some((c) => c.length > 0);
  if (hasAnyCond) {
    for (let i = 0; i < sections.length; i++) {
      if (sectionConds[i].length > 0 && conditionsMatch(sectionConds[i], value)) {
        chosen = sections[i];
        matchedCondition = true;
        break;
      }
    }
    if (!matchedCondition) {
      const fallbackIdx = sections.findIndex((_, i) => sectionConds[i].length === 0);
      if (fallbackIdx >= 0) chosen = sections[fallbackIdx];
      else chosen = sections[sections.length - 1] ?? "";
    }
  } else if (sections.length === 1) {
    chosen = sections[0] ?? "";
  } else if (sections.length === 2) {
    if (value < 0) { chosen = sections[1]; useAbs = true; }
    else chosen = sections[0];
  } else {
    if (value > 0) chosen = sections[0];
    else if (value < 0) { chosen = sections[1]; useAbs = true; }
    else chosen = sections[2];
  }
  if (chosen.trim() === "") return "";
  const { cleaned, percentCount } = stripBrackets(chosen);
  const numericValue = useAbs || matchedCondition ? Math.abs(value) : value;
  // Condition-selected sections still treat the value as-is; most conditions are positive.
  const sourceValue = useAbs ? Math.abs(value) : numericValue;
  if (sectionHasDateTokens(cleaned)) {
    return formatDateSection(sourceValue, cleaned);
  }
  const formatted = formatNumericSection(Math.abs(value), cleaned, percentCount);
  // Single-section negative values get an explicit minus in the default position.
  if (value < 0 && sections.length === 1 && !matchedCondition) {
    return formatted.startsWith("-") ? formatted : `-${formatted}`;
  }
  return formatted;
}

export function isBuiltInNumberFormat(code: string | undefined): boolean {
  return !!code && ["general", "comma", "currency", "percent", "scientific", "date", "time", "text"].includes(code);
}

export function excelSerialFromDate(date: Date): number {
  const utc = Date.UTC(date.getUTCFullYear(), date.getUTCMonth(), date.getUTCDate());
  const days = Math.floor((utc - Date.UTC(1899, 11, 30)) / 86400000);
  return days >= 60 ? days + 1 : days;
}
