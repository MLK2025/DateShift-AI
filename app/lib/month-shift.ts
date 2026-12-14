const daysInMonth = (year: number, month: number) => new Date(Date.UTC(year, month + 1, 0)).getUTCDate();

export function shiftParts(year: number, month: number, day: number, amount: number, preserveMonthEnd = false) {
  const absolute = month + amount;
  const nextYear = year + Math.floor(absolute / 12);
  const nextMonth = ((absolute % 12) + 12) % 12;
  const lastDay = daysInMonth(nextYear, nextMonth);
  return {
    year: nextYear,
    month: nextMonth,
    day: preserveMonthEnd && day === daysInMonth(year, month) ? lastDay : Math.min(day, lastDay),
  };
}
