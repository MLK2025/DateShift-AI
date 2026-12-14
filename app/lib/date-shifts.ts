import { shiftParts } from "./month-shift";

export type Direction = "forward" | "backward";
export type DateMatch = {
  id: number;
  sourceIndex: number;
  original: string;
  updated: string;
  context: string;
  reason: string;
  confidence: number;
  selected: boolean;
};

export type InstructionPlan = {
  months: number;
  direction: Direction;
  amount: number;
  excludeTerms: string[];
  includeTerms: string[];
  preserveMonthEnd: boolean;
  summary: string;
};

const monthsFull = ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"];
const monthLookup: Record<string, number> = Object.fromEntries(monthsFull.flatMap((month, index) => [[month.toLowerCase(), index], [month.slice(0, 3).toLowerCase(), index]]));
const monthPattern = "(?:January|February|March|April|May|June|July|August|September|October|November|December|Jan|Feb|Mar|Apr|Jun|Jul|Aug|Sep|Sept|Oct|Nov|Dec)";
const weekdayPattern = "(?:Monday|Tuesday|Wednesday|Thursday|Friday|Saturday|Sunday|Mon|Tue|Tues|Wed|Thu|Thur|Thurs|Fri|Sat|Sun)";
// PDF and Word extractors may insert spaces or use typographic dashes even
// when a date looks like `01-Dec-2025` on the page.
const flexibleDateSeparator = "[\\s\\u200B\\u2060]*[-‐‑‒–—−/.][\\s\\u200B\\u2060]*";
const weekdaysFull = ["Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"];
const weekdaysShort = ["Sun", "Mon", "Tue", "Wed", "Thu", "Fri", "Sat"];
const numberWords: Record<string, number> = {
  one: 1, two: 2, three: 3, four: 4, five: 5, six: 6, seven: 7, eight: 8,
  nine: 9, ten: 10, eleven: 11, twelve: 12, thirteen: 13, fourteen: 14,
  fifteen: 15, sixteen: 16, seventeen: 17, eighteen: 18, nineteen: 19,
  twenty: 20, "twenty-one": 21, "twenty-two": 22, "twenty-three": 23, "twenty-four": 24,
};

function daysInMonth(year: number, month: number) {
  return new Date(Date.UTC(year, month + 1, 0)).getUTCDate();
}

function ordinal(day: number) {
  if (day % 100 >= 11 && day % 100 <= 13) return `${day}th`;
  return `${day}${day % 10 === 1 ? "st" : day % 10 === 2 ? "nd" : day % 10 === 3 ? "rd" : "th"}`;
}

function matchCase(value: string, template: string) {
  if (template === template.toUpperCase()) return value.toUpperCase();
  if (template === template.toLowerCase()) return value.toLowerCase();
  return value;
}

function monthForTemplate(month: number, template: string) {
  const abbreviated = template.length <= 3 || /^sept$/i.test(template);
  const value = abbreviated ? monthsFull[month].slice(0, 3) : monthsFull[month];
  return matchCase(value, template);
}

function shiftValidParts(year: number, month: number, day: number, amount: number, preserveMonthEnd: boolean) {
  if (!Number.isInteger(year) || year < 1000 || year > 9999 || !Number.isInteger(month) || month < 0 || month > 11 || !Number.isInteger(day) || day < 1 || day > 31) return null;
  const shifted = shiftParts(year, month, Math.min(day, daysInMonth(year, month)), amount, preserveMonthEnd);
  return shifted.year >= 1000 && shifted.year <= 9999 ? shifted : null;
}

function weekdayForDate(year: number, month: number, day: number, template: string) {
  const weekday = new Date(Date.UTC(year, month, day)).getUTCDay();
  const value = template.length > 5 ? weekdaysFull[weekday] : weekdaysShort[weekday];
  return matchCase(value, template);
}

export function shiftDateLabel(value: string, amount: number, preserveMonthEnd = false) {
  const timestampDate = value.match(/^(Monday|Tuesday|Wednesday|Thursday|Friday|Saturday|Sunday|Mon|Tue|Tues|Wed|Thu|Thur|Thurs|Fri|Sat|Sun)(,?)\s+(January|February|March|April|May|June|July|August|September|October|November|December|Jan|Feb|Mar|Apr|Jun|Jul|Aug|Sep|Sept|Oct|Nov|Dec)\.?\s+(\d{1,2})(st|nd|rd|th)?(,)?\s+(\d{2}:\d{2}(?::\d{2})?)\s+((?:GMT|UTC)(?:[+-]\d{4})?)\s+(\d{4})$/i);
  if (timestampDate) {
    const [, rawWeekday, weekdayComma, rawMonth, rawDay, suffix, dayComma, time, timezone, rawYear] = timestampDate;
    const shifted = shiftValidParts(Number(rawYear), monthLookup[rawMonth.slice(0, 3).toLowerCase()], Number(rawDay), amount, preserveMonthEnd);
    if (!shifted) return value;
    const weekdayName = weekdayForDate(shifted.year, shifted.month, shifted.day, rawWeekday);
    const monthName = monthForTemplate(shifted.month, rawMonth);
    const day = suffix ? ordinal(shifted.day) : String(shifted.day).padStart(rawDay.length, "0");
    return `${weekdayName}${weekdayComma} ${monthName} ${day}${dayComma ?? ""} ${time} ${timezone} ${shifted.year}`;
  }

  const weekdayFirst = value.match(/^(Monday|Tuesday|Wednesday|Thursday|Friday|Saturday|Sunday|Mon|Tue|Tues|Wed|Thu|Thur|Thurs|Fri|Sat|Sun)(,?)\s+(January|February|March|April|May|June|July|August|September|October|November|December|Jan|Feb|Mar|Apr|Jun|Jul|Aug|Sep|Sept|Oct|Nov|Dec)\.?\s+(\d{1,2})(st|nd|rd|th)?(,)?\s+(\d{4})$/i);
  if (weekdayFirst) {
    const [, rawWeekday, weekdayComma, rawMonth, rawDay, suffix, dayComma, rawYear] = weekdayFirst;
    const shifted = shiftValidParts(Number(rawYear), monthLookup[rawMonth.slice(0, 3).toLowerCase()], Number(rawDay), amount, preserveMonthEnd);
    if (!shifted) return value;
    const weekdayName = weekdayForDate(shifted.year, shifted.month, shifted.day, rawWeekday);
    const monthName = monthForTemplate(shifted.month, rawMonth);
    const day = suffix ? ordinal(shifted.day) : String(shifted.day).padStart(rawDay.length, "0");
    return `${weekdayName}${weekdayComma} ${monthName} ${day}${dayComma ?? ""} ${shifted.year}`;
  }

  const weekdayDayFirst = value.match(/^(Monday|Tuesday|Wednesday|Thursday|Friday|Saturday|Sunday|Mon|Tue|Tues|Wed|Thu|Thur|Thurs|Fri|Sat|Sun)(,?)\s+(\d{1,2})(st|nd|rd|th)?\s+(January|February|March|April|May|June|July|August|September|October|November|December|Jan|Feb|Mar|Apr|Jun|Jul|Aug|Sep|Sept|Oct|Nov|Dec)\.?(,)?\s+(\d{4})$/i);
  if (weekdayDayFirst) {
    const [, rawWeekday, weekdayComma, rawDay, suffix, rawMonth, dayComma, rawYear] = weekdayDayFirst;
    const shifted = shiftValidParts(Number(rawYear), monthLookup[rawMonth.slice(0, 3).toLowerCase()], Number(rawDay), amount, preserveMonthEnd);
    if (!shifted) return value;
    const weekdayName = weekdayForDate(shifted.year, shifted.month, shifted.day, rawWeekday);
    const monthName = monthForTemplate(shifted.month, rawMonth);
    const day = suffix ? ordinal(shifted.day) : String(shifted.day).padStart(rawDay.length, "0");
    return `${weekdayName}${weekdayComma} ${day} ${monthName}${dayComma ?? ""} ${shifted.year}`;
  }

  const monthFirst = value.match(/^(January|February|March|April|May|June|July|August|September|October|November|December|Jan|Feb|Mar|Apr|Jun|Jul|Aug|Sep|Sept|Oct|Nov|Dec)\.?\s+(\d{1,2})(st|nd|rd|th)?(,)?\s+(\d{4})$/i);
  if (monthFirst) {
    const [, rawMonth, rawDay, suffix, comma, rawYear] = monthFirst;
    const shifted = shiftValidParts(Number(rawYear), monthLookup[rawMonth.slice(0, 3).toLowerCase()], Number(rawDay), amount, preserveMonthEnd);
    if (!shifted) return value;
    const monthName = monthForTemplate(shifted.month, rawMonth);
    const day = suffix ? ordinal(shifted.day) : String(shifted.day).padStart(rawDay.length, "0");
    return `${monthName} ${day}${comma ?? ""} ${shifted.year}`;
  }

  const dayFirst = value.match(/^(\d{1,2})(st|nd|rd|th)?\s+(January|February|March|April|May|June|July|August|September|October|November|December|Jan|Feb|Mar|Apr|Jun|Jul|Aug|Sep|Sept|Oct|Nov|Dec)\.?(,)?\s+(\d{4})$/i);
  if (dayFirst) {
    const [, rawDay, suffix, rawMonth, comma, rawYear] = dayFirst;
    const shifted = shiftValidParts(Number(rawYear), monthLookup[rawMonth.slice(0, 3).toLowerCase()], Number(rawDay), amount, preserveMonthEnd);
    if (!shifted) return value;
    const monthName = monthForTemplate(shifted.month, rawMonth);
    const day = suffix ? ordinal(shifted.day) : String(shifted.day).padStart(rawDay.length, "0");
    return `${day} ${monthName}${comma ?? ""} ${shifted.year}`;
  }

  const dayNamedSeparated = value.match(new RegExp(`^(\\d{1,2})(${flexibleDateSeparator})(${monthPattern})(${flexibleDateSeparator})(\\d{4})$`, "i"));
  if (dayNamedSeparated) {
    const [, rawDay, firstSeparator, rawMonth, secondSeparator, rawYear] = dayNamedSeparated;
    const shifted = shiftValidParts(Number(rawYear), monthLookup[rawMonth.slice(0, 3).toLowerCase()], Number(rawDay), amount, preserveMonthEnd);
    if (!shifted) return value;
    return `${String(shifted.day).padStart(rawDay.length, "0")}${firstSeparator}${monthForTemplate(shifted.month, rawMonth)}${secondSeparator}${shifted.year}`;
  }

  const monthNamedSeparated = value.match(new RegExp(`^(${monthPattern})(${flexibleDateSeparator})(\\d{1,2})(${flexibleDateSeparator})(\\d{4})$`, "i"));
  if (monthNamedSeparated) {
    const [, rawMonth, firstSeparator, rawDay, secondSeparator, rawYear] = monthNamedSeparated;
    const shifted = shiftValidParts(Number(rawYear), monthLookup[rawMonth.slice(0, 3).toLowerCase()], Number(rawDay), amount, preserveMonthEnd);
    if (!shifted) return value;
    return `${monthForTemplate(shifted.month, rawMonth)}${firstSeparator}${String(shifted.day).padStart(rawDay.length, "0")}${secondSeparator}${shifted.year}`;
  }

  const yearNamedSeparated = value.match(new RegExp(`^(\\d{4})(${flexibleDateSeparator})(${monthPattern})(${flexibleDateSeparator})(\\d{1,2})$`, "i"));
  if (yearNamedSeparated) {
    const [, rawYear, firstSeparator, rawMonth, secondSeparator, rawDay] = yearNamedSeparated;
    const shifted = shiftValidParts(Number(rawYear), monthLookup[rawMonth.slice(0, 3).toLowerCase()], Number(rawDay), amount, preserveMonthEnd);
    if (!shifted) return value;
    return `${shifted.year}${firstSeparator}${monthForTemplate(shifted.month, rawMonth)}${secondSeparator}${String(shifted.day).padStart(rawDay.length, "0")}`;
  }

  const yearFirstNumeric = value.match(new RegExp(`^(\\d{4})(${flexibleDateSeparator})(\\d{1,2})(${flexibleDateSeparator})(\\d{1,2})$`));
  if (yearFirstNumeric) {
    const [, rawYear, firstSeparator, rawMonth, secondSeparator, rawDay] = yearFirstNumeric;
    const shifted = shiftValidParts(Number(rawYear), Number(rawMonth) - 1, Number(rawDay), amount, preserveMonthEnd);
    if (!shifted) return value;
    return `${shifted.year}${firstSeparator}${String(shifted.month + 1).padStart(rawMonth.length, "0")}${secondSeparator}${String(shifted.day).padStart(rawDay.length, "0")}`;
  }

  const numeric = value.match(new RegExp(`^(\\d{1,2})(${flexibleDateSeparator})(\\d{1,2})(${flexibleDateSeparator})(\\d{4})$`));
  if (numeric) {
    const first = Number(numeric[1]);
    const second = Number(numeric[3]);
    const separatorCharacter = numeric[2].match(/[-‐‑‒–—−/.]/)?.[0] ?? "/";
    const dayFirstFormat = first > 12 || (second <= 12 && !/[/.]/.test(separatorCharacter));
    const rawDay = dayFirstFormat ? numeric[1] : numeric[3];
    const rawMonth = dayFirstFormat ? numeric[3] : numeric[1];
    const shifted = shiftValidParts(Number(numeric[5]), Number(rawMonth) - 1, Number(rawDay), amount, preserveMonthEnd);
    if (!shifted) return value;
    const month = String(shifted.month + 1).padStart(rawMonth.length, "0");
    const day = String(shifted.day).padStart(rawDay.length, "0");
    return dayFirstFormat ? `${day}${numeric[2]}${month}${numeric[4]}${shifted.year}` : `${month}${numeric[2]}${day}${numeric[4]}${shifted.year}`;
  }
  return value;
}

export function interpretInstruction(instruction: string, defaultMonths: number, defaultDirection: Direction): InstructionPlan {
  const normalized = instruction.toLowerCase().replace(/[’']/g, "'");
  const durationPattern = /(?<!\w)([-+−]?\d{1,2}|one|two|three|four|five|six|seven|eight|nine|ten|eleven|twelve|thirteen|fourteen|fifteen|sixteen|seventeen|eighteen|nineteen|twenty(?:-(?:one|two|three|four))?)\s*(?:calendar\s+)?months?\b/g;
  const numberMatch = Array.from(normalized.matchAll(durationPattern)).at(-1);
  const rawNumber = numberMatch?.[1];
  const parsedMonths = rawNumber ? (Math.abs(Number(rawNumber.replace("−", "-"))) || numberWords[rawNumber] || defaultMonths) : defaultMonths;
  const months = Math.max(1, Math.min(24, parsedMonths));

  let direction = defaultDirection;
  const durationIndex = numberMatch?.index ?? 0;
  const clauseStart = Math.max(normalized.lastIndexOf(".", durationIndex) + 1, normalized.lastIndexOf(";", durationIndex) + 1);
  const nearDuration = numberMatch ? normalized.slice(Math.max(clauseStart, durationIndex - 36), durationIndex + numberMatch[0].length + 24).split(/[.;\n]/, 1)[0] : normalized;
  const requestedDirection = nearDuration.match(/\b(backwards?|back|earlier|subtract|minus|forward|later|add|plus|ahead)\b/);
  if (requestedDirection) direction = /^(back|earlier|subtract|minus)/.test(requestedDirection[0]) ? "backward" : "forward";
  else if (/\b(?:before|previous|prior)\b/.test(nearDuration)) direction = "backward";
  else if (/\bafter\b/.test(nearDuration)) direction = "forward";
  if (rawNumber && /^[-−]/.test(rawNumber)) direction = "backward";
  if (rawNumber?.startsWith("+")) direction = "forward";

  const contextTerms: Array<{ test: RegExp; terms: string[]; label: string }> = [
    { test: /sign(?:ed|ature|ing)?/, terms: ["sign", "signature", "signed"], label: "signature dates" },
    { test: /effective|commencement|start/, terms: ["effective", "commencement", "start"], label: "effective dates" },
    { test: /expir(?:y|ation|es)|end date/, terms: ["expiry", "expiration", "expires", "end date"], label: "expiry dates" },
    { test: /renewal|renew/, terms: ["renewal", "renew"], label: "renewal dates" },
    { test: /payment|invoice|due date/, terms: ["payment", "invoice", "due"], label: "payment dates" },
    { test: /deadline|reporting/, terms: ["deadline", "reporting"], label: "deadline dates" },
  ];
  const exclusionLanguage = /\b(skip|exclude|except|unchanged|do not|don't|leave|ignore)\b/;
  const onlyLanguage = /\b(only|just)\b/;
  const excludeTerms: string[] = [];
  const includeTerms: string[] = [];
  const excludedLabels: string[] = [];
  const includedLabels: string[] = [];

  for (const context of contextTerms) {
    const match = normalized.match(context.test);
    if (!match || match.index === undefined) continue;
    const nearbyInstruction = normalized.slice(Math.max(0, match.index - 42), match.index + match[0].length + 34);
    if (exclusionLanguage.test(nearbyInstruction)) {
      excludeTerms.push(...context.terms);
      excludedLabels.push(context.label);
    } else if (onlyLanguage.test(nearbyInstruction)) {
      includeTerms.push(...context.terms);
      includedLabels.push(context.label);
    }
  }

  const preserveMonthEnd = /month[ -]?end|end of (?:the )?(?:new )?month|last day of (?:the )?month/.test(normalized);
  const directionLabel = direction === "forward" ? "forward" : "backward";
  let summary = `Move ${includedLabels.length ? `only ${includedLabels.join(" and ")}` : "all detected dates"} ${directionLabel} by ${months} month${months === 1 ? "" : "s"}`;
  if (excludedLabels.length) summary += `, leaving ${excludedLabels.join(" and ")} unchanged`;
  if (preserveMonthEnd) summary += ", preserving month-end dates";
  summary += ".";

  return { months, direction, amount: months * (direction === "forward" ? 1 : -1), excludeTerms, includeTerms, preserveMonthEnd, summary };
}

function contextAround(text: string, index: number, length: number) {
  const beforeBreak = Math.max(text.lastIndexOf(".", index - 1) + 1, text.lastIndexOf("\n", index - 1) + 1, index - 70, 0);
  const period = text.indexOf(".", index + length);
  const newline = text.indexOf("\n", index + length);
  const stops = [period, newline].filter((value) => value >= 0);
  const nextBreak = stops.length ? Math.min(...stops) + 1 : text.length;
  const end = Math.min(nextBreak, index + length + 90);
  let context = text.slice(beforeBreak, end).replace(/\s+/g, " ").trim();
  if (context.length > 145) context = `${context.slice(0, 142)}…`;
  return context;
}

function isSingleEdit(value: string, known: string) {
  if (Math.abs(value.length - known.length) > 1) return false;
  let index = 0;
  while (value[index] !== undefined && value[index] === known[index]) index++;
  if (known.length > value.length) return value.slice(index) === known.slice(index + 1);
  if (value.length > known.length) return value.slice(index + 1) === known.slice(index);
  return value.slice(index + 1) === known.slice(index + 1) ||
    (value[index] === known[index + 1] && value[index + 1] === known[index] && value.slice(index + 2) === known.slice(index + 2));
}

const possibleMonthTypo = new RegExp(`\\b\\d{1,2}${flexibleDateSeparator}([a-z]{3,10})${flexibleDateSeparator}\\d{4}\\b`, "gi");

function correctNamedMonth(value: string) {
  const token = Array.from(value.matchAll(possibleMonthTypo))[0]?.[1];
  if (!token || monthLookup[token.toLowerCase()] !== undefined || /^sept$/i.test(token)) return null;
  const candidates = monthsFull.filter((name) => isSingleEdit(token.toLowerCase(), name.toLowerCase()) || isSingleEdit(token.toLowerCase(), name.slice(0, 3).toLowerCase()));
  if (candidates.length !== 1) return null;
  return value.replace(token, matchCase(token.length <= 4 ? candidates[0].slice(0, 3) : candidates[0], token));
}

export function findDates(text: string, plan: InstructionPlan) {
  const clockTime = "\\d{2}:\\d{2}(?::\\d{2})?";
  const timezone = "(?:GMT|UTC)(?:[+-]\\d{4})?";
  const patterns = [
    new RegExp(`\\b${weekdayPattern},?\\s+${monthPattern}\\.?\\s+\\d{1,2}(?:st|nd|rd|th)?[,]?\\s+${clockTime}\\s+${timezone}\\s+\\d{4}\\b`, "gi"),
    new RegExp(`\\b(?:${weekdayPattern},?\\s+)?${monthPattern}\\.?\\s+\\d{1,2}(?:st|nd|rd|th)?[,]?\\s+\\d{4}\\b`, "gi"),
    new RegExp(`\\b${weekdayPattern},?\\s+\\d{1,2}(?:st|nd|rd|th)?\\s+${monthPattern}\\.?[,]?\\s+\\d{4}\\b`, "gi"),
    new RegExp(`\\b\\d{1,2}(?:st|nd|rd|th)?\\s+${monthPattern}\\.?[,]?\\s+\\d{4}\\b`, "gi"),
    new RegExp(`\\b\\d{1,2}${flexibleDateSeparator}${monthPattern}${flexibleDateSeparator}\\d{4}\\b`, "gi"),
    new RegExp(`\\b${monthPattern}${flexibleDateSeparator}\\d{1,2}${flexibleDateSeparator}\\d{4}\\b`, "gi"),
    new RegExp(`\\b\\d{4}${flexibleDateSeparator}${monthPattern}${flexibleDateSeparator}\\d{1,2}\\b`, "gi"),
    new RegExp(`\\b\\d{4}${flexibleDateSeparator}\\d{1,2}${flexibleDateSeparator}\\d{1,2}\\b`, "g"),
    new RegExp(`\\b\\d{1,2}${flexibleDateSeparator}\\d{1,2}${flexibleDateSeparator}\\d{4}\\b`, "g"),
    possibleMonthTypo,
  ];
  const hits: Array<{ value: string; index: number }> = [];
  patterns.forEach((pattern) => {
    for (const match of text.matchAll(pattern)) hits.push({ value: match[0], index: match.index ?? 0 });
  });

  let skipped = 0;
  let needsReview = 0;
  let previousEnd = -1;
  const dates = hits
    .sort((a, b) => a.index - b.index || b.value.length - a.value.length)
    .flatMap((hit) => {
      if (hit.index < previousEnd || hit.value.includes("\n")) return [];
      const correctedMonth = correctNamedMonth(hit.value);
      const source = correctedMonth ?? hit.value;
      const updated = shiftDateLabel(source, plan.amount, plan.preserveMonthEnd);
      if (updated === source) return [];
      previousEnd = hit.index + hit.value.length;
      const normalizedDate = shiftDateLabel(source, 0);
      const correctedDay = source.match(/\d+/g)?.map(Number).join("/") !== normalizedDate.match(/\d+/g)?.map(Number).join("/");
      const weekday = source.match(new RegExp(`^${weekdayPattern}\\b`, "i"))?.[0];
      const correctedWeekday = weekday && !normalizedDate.toLowerCase().startsWith(weekday.slice(0, 3).toLowerCase());
      const context = contextAround(text, hit.index, hit.value.length);
      const normalizedContext = context.toLowerCase();
      const isExcluded = plan.excludeTerms.some((term) => normalizedContext.includes(term));
      const isIncluded = !plan.includeTerms.length || plan.includeTerms.some((term) => normalizedContext.includes(term));
      const matchesInstruction = !isExcluded && isIncluded;
      const correction = correctedMonth || correctedDay;
      const shouldUpdate = matchesInstruction && !correction;
      if (!matchesInstruction) skipped += 1;
      else if (correction) needsReview += 1;
      return [{
        id: 0,
        sourceIndex: hit.index,
        original: hit.value,
        updated,
        context,
        reason: !matchesInstruction ? "Left unchanged because it does not match the instruction."
          : correction ? `Review this proposed correction. Interpreted the source as ${normalizedDate} before shifting.`
          : `Moved ${plan.direction} ${plan.months} month${plan.months === 1 ? "" : "s"}.${correctedWeekday ? " Corrected the weekday using the calendar date." : ""}`,
        confidence: correction ? 70 : /[A-Za-z]/.test(hit.value) || /^\d{4}-/.test(hit.value) ? 99 : 94,
        selected: shouldUpdate,
      }];
    })
    .map((date, index) => ({ ...date, id: index + 1 }));

  return { dates, skipped, needsReview };
}
