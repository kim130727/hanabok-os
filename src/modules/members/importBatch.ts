import type { ImportBatch, ImportBatchRow } from "./contracts/workspace";

type Identity = { id: number; name: string; member_no: string; phone?: string; raw_phone?: string };
type Fields = Record<string, string>;

const columns = new Map([
  ["교적번호", "member_no"], ["번호", "member_no"], ["회원번호", "member_no"], ["교인번호", "member_no"],
  ["성명", "name"], ["이름", "name"], ["교인명", "name"], ["연락처", "phone"],
  ["전화번호", "phone"], ["휴대폰", "phone"], ["이메일", "email"], ["직분", "position"],
  ["상태", "status"], ["주소", "address"],
]);
export const statuses = new Map([
  ["재적", "ACTIVE"], ["등록교인", "ACTIVE"], ["새가족", "NEWCOMER"], ["휴면", "DORMANT"],
  ["이명", "TRANSFERRED"], ["별세", "DECEASED"], ["탈퇴", "WITHDRAWN"],
]);

// Retain physical line numbers even for blank lines and quoted multiline cells.
export function csvRows(input: string, includeBlank = false) {
  const text = input.replace(/^\uFEFF/, "").replace(/\r\n?/g, "\n");
  const rows: { number: number; cells: string[] }[] = [];
  let cells: string[] = [], value = "", line = 1, start = 1;
  let quoted = false, closed = false;
  for (let i = 0; i <= text.length; i++) {
    const c = text[i] ?? "\n";
    if (quoted) {
      if (c === '"' && text[i + 1] === '"') { value += '"'; i++; }
      else if (c === '"') { quoted = false; closed = true; }
      else { value += c; if (c === "\n") line++; }
    } else if (c === "," || c === "\n") {
      cells.push(value.trim());
      value = "";
      closed = false;
      if (c === "\n") {
        if (cells.some(Boolean) || (includeBlank && i < text.length)) rows.push({ number: start, cells });
        start = ++line;
        cells = [];
      }
    } else if (c === '"' && !value && !closed) quoted = true;
    else if (c === '"' || (closed && c.trim())) throw new Error(start + "행 따옴표 오류");
    else value += c;
  }
  if (quoted) throw new Error(start + "행 따옴표가 닫히지 않았습니다.");
  return rows;
}

function identityIndex(existing: Identity[]) {
  const ids = new Map<string, number>();
  function keys(name: string, no: string, phone = "") {
    const digits = phone.replace(/\D/g, "");
    const result = [];
    if (no) result.push("id:" + no.toLowerCase());
    if (digits) result.push("tel:" + name + ":" + digits);
    if (!no && !digits) result.push("name:" + name);
    return result;
  }
  for (const item of existing) {
    const all = keys(item.name, item.member_no, item.raw_phone ?? item.phone);
    for (const key of [...all, "name:" + item.name]) ids.set(key, item.id);
  }
  return (data: Fields) => {
    const all = keys(data.name, data.member_no, data.phone);
    for (const key of all) if (ids.has(key)) return ids.get(key)!;
    for (const key of [...all, "name:" + data.name]) ids.set(key, 0);
    return null;
  };
}

export async function reviewCsv(file: File, id: number, existing: Identity[], checkColumns?: (keys: readonly string[]) => void) {
  if (!/\.csv$/i.test(file.name)) throw new Error("이 환경에서는 UTF-8 CSV만 지원합니다.");
  const [header, ...records] = csvRows(new TextDecoder("utf-8", { fatal: true }).decode(await file.arrayBuffer()));
  if (!header || !records.length) throw new Error("CSV 헤더와 데이터 행이 필요합니다.");
  const keys = header.cells.map(value => {
    const key = value.toLowerCase().replace(/\s/g, "");
    return columns.get(key) ?? key;
  });
  if (!keys.includes("name") || new Set(keys).size !== keys.length ||
      keys.some(key => !["name","member_no","phone","email","address","status","position"].includes(key))) {
    throw new Error(header.number + "행 헤더를 확인하세요. 성명 필수, 중복·미지원 열은 허용하지 않습니다.");
  }
  checkColumns?.(keys);
  const duplicate = identityIndex(existing);
  const candidates: Fields[] = [];
  const summary = { total_rows: records.length, valid_rows: 0, duplicate_rows: 0, error_rows: 0 };
  const rows = records.map(({ number, cells }) => {
    const data: Fields = Object.fromEntries(keys.map((key, i) => [key, cells[i] ?? ""]));
    const errors: string[] = [];
    if (cells.length !== keys.length) errors.push("헤더와 열 수가 다릅니다.");
    if (!data.name) errors.push("성명이 비어 있습니다.");
    if (data.phone && !/^\+?[\d ()-]+$/.test(data.phone)) errors.push("연락처 형식을 확인하세요.");
    data.status = statuses.get(data.status) ?? (data.status || "ACTIVE");
    if (![...statuses.values()].includes(data.status)) errors.push("알 수 없는 상태입니다.");
    const match = errors.length ? null : duplicate(data);
    const row: ImportBatchRow = {
      id: number, row_number: number, name: data.name, member_no: data.member_no ?? "",
      errors, duplicate_member_id: match || null,
      resolution: errors.length ? "SKIP" : match !== null ? "PENDING" : "CREATE",
    };
    if (errors.length) summary.error_rows++;
    else if (match !== null) summary.duplicate_rows++;
    else { summary.valid_rows++; candidates.push(data); }
    return row;
  });
  const batch: ImportBatch = { id, filename: file.name, status: "STAGED", summary, rows, created_at: new Date().toISOString() };
  return {
    batch,
    // Keep the reviewed data private. A caller cannot turn an error into a create.
    pending(current: Identity[]) {
      const seen = identityIndex(current);
      return candidates.filter(data => seen(data) === null);
    },
  };
}

function reportedFailure(value: object) {
  const result = value as { status?: unknown; ok?: boolean; success?: boolean; error?: unknown };
  return result.ok === false || result.success === false || Boolean(result.error) ||
    ["FAILED", "FAILURE", "ERROR", "UNSUPPORTED"].includes(String(result.status).toUpperCase());
}

export function checkedBatch(batch: ImportBatch) {
  const s = batch?.summary;
  if (!batch || !Number.isSafeInteger(batch.id) || batch.id <= 0 || !s ||
      ![s.total_rows, s.valid_rows, s.duplicate_rows, s.error_rows].every(n => Number.isSafeInteger(n) && n >= 0) ||
      !s.total_rows || s.valid_rows + s.duplicate_rows + s.error_rows !== s.total_rows ||
      (batch.rows && (!Array.isArray(batch.rows) || batch.rows.length > s.total_rows)) ||
      reportedFailure(batch) || String(batch.status).toUpperCase() === "APPLIED") {
    throw new Error("사전 검사 결과가 비어 있거나 건수가 맞지 않습니다.");
  }
  return batch;
}

export function checkedApply(result: {created: number; skipped: number}, batch?: ImportBatch) {
  if (!result || reportedFailure(result) || ![result.created, result.skipped].every(n => Number.isSafeInteger(n) && n >= 0) ||
      result.created + result.skipped === 0 ||
      (batch && (result.created + result.skipped < batch.summary.valid_rows ||
        result.created > batch.summary.valid_rows ||
        result.created + result.skipped > batch.summary.total_rows))) {
    throw new Error("등록 결과를 확인할 수 없습니다. 명부를 먼저 확인하세요.");
  }
  return result;
}
