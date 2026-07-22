// تبدیل بین تقویم میلادی و شمسی (جلالی) — بدون هیچ وابستگی خارجی
// الگوریتم بر پایه‌ی محاسبات نجومی استاندارد تقویم جلالی (همون روشی که در
// بیشتر کتابخانه‌های تبدیل تاریخ فارسی استفاده می‌شه) پیاده‌سازی شده.

function div(a: number, b: number) {
  return ~~(a / b);
}
function mod(a: number, b: number) {
  return a - ~~(a / b) * b;
}

// نقاط شکست چرخه‌ی کبیسه‌های تقویم جلالی
const BREAKS = [
  -61, 9, 38, 199, 426, 686, 756, 818, 1111, 1181, 1210, 1635, 2060, 2097,
  2192, 2262, 2324, 2394, 2456, 3178,
];

function jalCal(jy: number) {
  const bl = BREAKS.length;
  const gy = jy + 621;
  let leapJ = -14;
  let jp = BREAKS[0];
  if (jy < jp || jy >= BREAKS[bl - 1]) {
    throw new Error(`سال جلالی نامعتبر: ${jy}`);
  }
  let jump = 0;
  for (let i = 1; i < bl; i += 1) {
    const jm = BREAKS[i];
    jump = jm - jp;
    if (jy < jm) break;
    leapJ = leapJ + div(jump, 33) * 8 + div(mod(jump, 33), 4);
    jp = jm;
  }
  let n = jy - jp;
  leapJ = leapJ + div(n, 33) * 8 + div(mod(n, 33) + 3, 4);
  if (mod(jump, 33) === 4 && jump - n === 4) leapJ += 1;
  const leapG = div(gy, 4) - div((div(gy, 100) + 1) * 3, 4) - 150;
  const march = 20 + leapJ - leapG;
  if (jump - n < 6) n = n - jump + div(jump, 33) * 33;
  let leap = mod(mod(n + 1, 33) - 1, 4);
  if (leap === -1) leap = 4;
  return { leap, gy, march };
}

function g2d(gy: number, gm: number, gd: number) {
  let d =
    div((gy + div(gm - 8, 6) + 100100) * 1461, 4) +
    div(153 * mod(gm + 9, 12) + 2, 5) +
    gd -
    34840408;
  d = d - div(div(gy + 100100 + div(gm - 8, 6), 100) * 3, 4) + 752;
  return d;
}

function d2g(jdn: number) {
  let j = 4 * jdn + 139361631;
  j = j + div(div(4 * jdn + 183187720, 146097) * 3, 4) * 4 - 3908;
  const i = div(mod(j, 1461), 4) * 5 + 308;
  const gd = div(mod(i, 153), 5) + 1;
  const gm = mod(div(i, 153), 12) + 1;
  const gy = div(j, 1461) - 100100 + div(8 - gm, 6);
  return { gy, gm, gd };
}

function j2d(jy: number, jm: number, jd: number) {
  const r = jalCal(jy);
  return g2d(r.gy, 3, r.march) + (jm - 1) * 31 - div(jm, 7) * (jm - 7) + jd - 1;
}

function d2j(jdn: number) {
  const gy = d2g(jdn).gy;
  let jy = gy - 621;
  const r = jalCal(jy);
  const jdn1f = g2d(gy, 3, r.march);
  let k = jdn - jdn1f;
  if (k >= 0) {
    if (k <= 185) {
      const jm = 1 + div(k, 31);
      const jd = mod(k, 31) + 1;
      return { jy, jm, jd };
    }
    k -= 186;
  } else {
    jy -= 1;
    k += 179;
    if (r.leap === 1) k += 1;
  }
  const jm = 7 + div(k, 30);
  const jd = mod(k, 30) + 1;
  return { jy, jm, jd };
}

export type JalaliDate = { jy: number; jm: number; jd: number };
export type GregorianDate = { gy: number; gm: number; gd: number };

export function toJalali(gy: number, gm: number, gd: number): JalaliDate {
  return d2j(g2d(gy, gm, gd));
}

export function toGregorian(jy: number, jm: number, jd: number): GregorianDate {
  return d2g(j2d(jy, jm, jd));
}

export function isLeapJalaliYear(jy: number): boolean {
  return jalCal(jy).leap === 0;
}

export function jalaliMonthLength(jy: number, jm: number): number {
  if (jm <= 6) return 31;
  if (jm <= 11) return 30;
  return isLeapJalaliYear(jy) ? 30 : 29;
}

export const JALALI_MONTH_NAMES = [
  "فروردین",
  "اردیبهشت",
  "خرداد",
  "تیر",
  "مرداد",
  "شهریور",
  "مهر",
  "آبان",
  "آذر",
  "دی",
  "بهمن",
  "اسفند",
];

const PERSIAN_DIGITS = "۰۱۲۳۴۵۶۷۸۹";

// اعداد لاتین یک رشته رو به ارقام فارسی تبدیل می‌کنه (فقط برای نمایش استفاده می‌شه)
export function toPersianDigits(value: string | number): string {
  return String(value).replace(/\d/g, (d) => PERSIAN_DIGITS[Number(d)]);
}

function pad2(n: number) {
  return String(n).padStart(2, "0");
}

// یک Date جاوااسکریپتی رو به رشته‌ی شمسی YYYY-MM-DD تبدیل می‌کنه
export function dateToJalaliStr(date: Date): string {
  const { jy, jm, jd } = toJalali(
    date.getFullYear(),
    date.getMonth() + 1,
    date.getDate(),
  );
  return `${jy}-${pad2(jm)}-${pad2(jd)}`;
}

// تاریخ شمسی امروز، به‌صورت رشته‌ی YYYY-MM-DD
export function todayJalaliStr(): string {
  return dateToJalaliStr(new Date());
}

// کلید ماه شمسی جاری، به‌صورت YYYY-MM
export function currentJalaliMonthKey(): string {
  return todayJalaliStr().slice(0, 7);
}

// یک رشته‌ی تاریخ شمسی (YYYY-MM-DD) رو پارس می‌کنه؛ اگر نامعتبر بود null برمی‌گردونه
export function parseJalaliStr(s: string): JalaliDate | null {
  const m = /^(\d{1,4})-(\d{1,2})-(\d{1,2})$/.exec(s.trim());
  if (!m) return null;
  const jy = Number(m[1]);
  const jm = Number(m[2]);
  const jd = Number(m[3]);
  if (!isValidJalaliDate(jy, jm, jd)) return null;
  return { jy, jm, jd };
}

export function isValidJalaliDate(jy: number, jm: number, jd: number): boolean {
  if (!Number.isInteger(jy) || !Number.isInteger(jm) || !Number.isInteger(jd))
    return false;
  if (jy < 1 || jm < 1 || jm > 12 || jd < 1) return false;
  try {
    return jd <= jalaliMonthLength(jy, jm);
  } catch {
    return false;
  }
}

export function isValidJalaliDateStr(s: string): boolean {
  return parseJalaliStr(s) !== null;
}

export function formatJalaliStr(jy: number, jm: number, jd: number): string {
  return `${jy}-${pad2(jm)}-${pad2(jd)}`;
}

// برچسب فارسی یک کلید ماه شمسی (YYYY-MM) مثلاً «خرداد ۱۴۰۵»
export function jalaliMonthKeyLabel(monthKey: string): string {
  const [y, m] = monthKey.split("-").map(Number);
  const name = JALALI_MONTH_NAMES[m - 1] ?? "";
  return `${name} ${toPersianDigits(y)}`;
}

// یک کلید ماه شمسی (YYYY-MM) رو با delta ماه جابه‌جا می‌کنه (مثبت یا منفی)
export function shiftJalaliMonthKey(monthKey: string, delta: number): string {
  let [y, m] = monthKey.split("-").map(Number);
  m += delta;
  while (m > 12) {
    m -= 12;
    y += 1;
  }
  while (m < 1) {
    m += 12;
    y -= 1;
  }
  return `${y}-${pad2(m)}`;
}

// یک رشته‌ی تاریخ شمسی رو به معادل قابل‌نمایش با ارقام فارسی تبدیل می‌کنه
export function displayJalaliStr(s: string): string {
  return toPersianDigits(s);
}
