// Never round-trip identifiers through Number. An apostrophe is the editor's
// text escape and is removed once by the WASM writer, not by the adapter.
export const defaultSeparators = Object.freeze({ decimal: ".", group: "," });

export function parseCellInput(input, {decimal, group} = defaultSeparators) {
  const accept = { action: "accept" };
  if (!input || input.startsWith("'") || input.startsWith("=")) return accept;
  const literal = () => ({ action: "replace", input: "'" + input });
  const raw = input.trim();
  // Leave dates, percentages, currency, booleans and normal prose to the engine.
  const match = /^([+-]?)([\d., \u00a0\u202f]+)([eE][+-]?\d+)?$/.exec(raw);
  if (!match || !/\d/.test(match[2])) return accept;
  const [, sign, mantissa, exponent = ""] = match;
  const parts = mantissa.split(decimal);
  if (parts.length > 2) return literal();
  const [whole, fraction] = parts;
  if (fraction !== undefined && !/^\d*$/.test(fraction)) return literal();

  let digits = whole;
  if (!/^\d*$/.test(whole)) {
    if (!group) return literal();
    const groups = (group === " " ? whole.replace(/[\u00a0\u202f]/g, " ") : whole).split(group);
    if (!/^\d{1,3}$/.test(groups[0]) || !groups.slice(1).every(s => /^\d{3}$/.test(s))) return literal();
    digits = groups.join("");
  }
  const integer = fraction === undefined && !exponent;
  if (integer && digits.length > 15) return { ...literal(), precision: true };
  if (integer && /^0\d/.test(digits)) return literal();

  const number = sign + (digits || "0") + (fraction ? "." + fraction : "") + exponent;
  if (exponent) {
    const value = Number(number);
    if (!Number.isFinite(value) || (value === 0 && /[1-9]/.test(mantissa))) return literal();
  }
  return number === input ? accept : { action: "replace", input: number };
}
