// Dates are calendar values, never local timestamps.
export function validDay(day: unknown): day is string {
  if (typeof day !== "string" || !/^[1-9]\d{3}-\d\d-\d\d$/.test(day)) return false;
  const time = Date.parse(day);
  return Number.isFinite(time) && new Date(time).toISOString().slice(0,10) === day;
}

export const cycles = {
  WEEKLY: "매주", MONTHLY: "매월", QUARTERLY: "분기", YEARLY: "매년",
};
export type Cycle = keyof typeof cycles;
