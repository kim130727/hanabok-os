import type { OfficeDocumentItem } from "../../types/office";

export type SearchOrder = "default" | "title-asc" | "title-desc" | "size-asc" | "size-desc" | "date-asc" | "date-desc";
export interface DocumentQuery {
  title: string;
  format: string;
  author: string;
  department: string;
  from: string;
  to: string;
  starred: boolean;
  order: SearchOrder;
  page: number;
  size: number;
}

export const defaultQuery: DocumentQuery = {
  title: "", format: "", author: "", department: "", from: "", to: "",
  starred: false, order: "default", page: 1, size: 10,
};

const collator = new Intl.Collator("ko", { numeric: true, sensitivity: "base" });
const normalize = (value: string) => value.normalize("NFC").toLocaleLowerCase("ko").trim();

export function localDay(timestamp: string) {
  const time = new Date(timestamp);
  if (!Number.isFinite(time.getTime())) return "";
  const pad = (n: number) => String(n).padStart(2, "0");
  return [time.getFullYear(), pad(time.getMonth()+1), pad(time.getDate())].join("-");
}

// The caller supplies only the current user's authorized view. Derive facets before pagination.
export function searchDocuments(documents: OfficeDocumentItem[], query: DocumentQuery) {
  const authors = new Map<number, string>();
  const departments = new Map<number, string>();
  const term = normalize(query.title);
  const formats = query.format.split(",");
  const invalidRange = Boolean(query.from && query.to && query.from > query.to);
  const matches = documents.filter(doc => {
    authors.set(doc.created_by.id, doc.created_by.display_name);
    if (doc.department) departments.set(doc.department.id, doc.department.name);
    if (invalidRange || (term && !normalize(doc.title).includes(term))) return false;
    if (query.format && !formats.includes(doc.doc_type)) return false;
    if (query.starred && !doc.is_starred) return false;
    if (query.author && String(doc.created_by.id) !== query.author) return false;
    if (query.department && String(doc.department?.id ?? "none") !== query.department) return false;
    if (query.from || query.to) {
      const day = localDay(doc.updated_at);
      if (!day || (query.from && day < query.from) || (query.to && day > query.to)) return false;
    }
    return true;
  });

  const [key, direction] = query.order.split("-");
  if (key !== "default") {
    matches.sort((a, b) => {
      let diff: number;
      if (key === "title") diff = collator.compare(a.title, b.title);
      else if (key === "size") diff = a.file_size - b.file_size;
      else {
        const x = Date.parse(a.updated_at), y = Date.parse(b.updated_at);
        if (isNaN(x) !== isNaN(y)) return isNaN(x) ? 1 : -1;
        diff = x - y;
      }
      return (direction === "desc" ? -diff : diff) || a.id - b.id;
    });
  }
  const total = matches.length;
  const size = [5, 10, 25, 50].includes(query.size) ? query.size : 10;
  const pages = Math.max(1, Math.ceil(total / size));
  const page = Math.max(1, Math.min(pages, Math.floor(query.page) || 1));
  const start = (page - 1) * size;
  const rows = matches.slice(start, start + size);
  const options = (map: Map<number,string>) => [...map].sort((a,b) => collator.compare(a[1], b[1]) || a[0]-b[0]);
  return { rows, total, page, pages, start, invalidRange,
    authors: options(authors), departments: options(departments) };
}
