/** Whole positive Korean won. Never coerce blanks, malformed grouping or null to zero. */
export function won(value: unknown): number {
  let amount = value;
  if (typeof value === "string") {
    const match = /^[₩￦]?\s*(\d{1,3}(?:,\d{3})+|\d+)\s*(만)?\s*원?$/.exec(value.trim());
    if (match) amount = Number(match[1].replaceAll(",", "")) * (match[2] ? 10000 : 1);
  }
  if (typeof amount !== "number" || !Number.isSafeInteger(amount) || amount <= 0) {
    throw new Error("금액은 1원 이상의 안전한 정수로 입력하세요.");
  }
  return amount;
}

export function expenseAmounts(body: Record<string, unknown>) {
  if (!body || typeof body !== "object") throw new Error("지출 금액이 없습니다.");
  if ("lines" in body && (!Array.isArray(body.lines) || !body.lines.length)) {
    throw new Error("지출 항목을 한 개 이상 입력하세요.");
  }
  const lines = Array.isArray(body.lines) ? body.lines.map((line, index) => {
    try {
      return { ...line, amount: won(line?.amount) };
    } catch {
      throw new Error(String(index + 1) + "번째 항목 금액을 확인하세요.");
    }
  }) : [];
  const total = lines.length
    ? won(lines.reduce((sum, line) => sum + line.amount, 0))
    : won(body.total_amount ?? body.amount);
  for (const key of ["amount", "total_amount"]) {
    if (key in body && won(body[key]) !== total) throw new Error("항목 합계와 지출 금액이 다릅니다.");
  }
  return { lines, total };
}
