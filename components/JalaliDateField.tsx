"use client";

import {
  JALALI_MONTH_NAMES,
  isValidJalaliDate,
  jalaliMonthLength,
  parseJalaliStr,
  formatJalaliStr,
  todayJalaliStr,
} from "@/lib/jalali";

type Props = {
  value: string; // YYYY-MM-DD (شمسی)
  onChange: (value: string) => void;
  className?: string;
  compact?: boolean;
};

const [TODAY_JY] = todayJalaliStr().split("-").map(Number);
// بازه‌ی سال قابل انتخاب: از ۱۳۹۰ تا ۱۰ سال جلوتر از امسال، برای پوشش تاریخ‌های قدیمی و آینده
const YEAR_MIN = 1390;
const YEAR_MAX = TODAY_JY + 10;
const YEARS = Array.from(
  { length: YEAR_MAX - YEAR_MIN + 1 },
  (_, i) => YEAR_MAX - i,
);

const selectClass =
  "bg-neutral-800/80 border border-neutral-700 rounded-lg py-2 text-sm text-center outline-none focus:border-violet-500 transition appearance-none cursor-pointer";
const selectClassCompact =
  "bg-neutral-900/80 border border-neutral-700 rounded-lg py-1.5 text-xs text-center outline-none focus:border-violet-500 transition appearance-none cursor-pointer";

export default function JalaliDateField({
  value,
  onChange,
  className,
  compact,
}: Props) {
  const parsed = parseJalaliStr(value);
  const fallback = parseJalaliStr(todayJalaliStr())!;
  const { jy, jm, jd } = parsed ?? fallback;

  const dayCount = jalaliMonthLength(jy, jm);
  const days = Array.from({ length: dayCount }, (_, i) => i + 1);

  function update(nextJy: number, nextJm: number, nextJd: number) {
    const maxDay = jalaliMonthLength(nextJy, nextJm);
    const safeDay = Math.min(nextJd, maxDay);
    if (!isValidJalaliDate(nextJy, nextJm, safeDay)) return;
    onChange(formatJalaliStr(nextJy, nextJm, safeDay));
  }

  const sc = compact ? selectClassCompact : selectClass;

  return (
    <div className={`grid grid-cols-3 gap-1.5 ${className ?? ""}`} dir="rtl">
      <select
        value={jd}
        onChange={(e) => update(jy, jm, Number(e.target.value))}
        className={sc}
        aria-label="روز"
      >
        {days.map((d) => (
          <option key={d} value={d}>
            {d}
          </option>
        ))}
      </select>
      <select
        value={jm}
        onChange={(e) => update(jy, Number(e.target.value), jd)}
        className={sc}
        aria-label="ماه"
      >
        {JALALI_MONTH_NAMES.map((name, i) => (
          <option key={name} value={i + 1}>
            {name}
          </option>
        ))}
      </select>
      <select
        value={jy}
        onChange={(e) => update(Number(e.target.value), jm, jd)}
        className={sc}
        aria-label="سال"
      >
        {YEARS.map((y) => (
          <option key={y} value={y}>
            {y}
          </option>
        ))}
      </select>
    </div>
  );
}
