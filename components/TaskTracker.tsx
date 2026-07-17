"use client";

import { useEffect, useMemo, useRef, useState } from "react";
import * as XLSX from "xlsx";

type Task = {
  id: string;
  title: string;
  date: string; // YYYY-MM-DD
  startTime: string; // HH:mm
  endTime: string; // HH:mm
  done: boolean;
};

type EditDraft = {
  title: string;
  date: string;
  startTime: string;
  endTime: string;
};

const STORAGE_KEY = "worktracker:tasks:v1";

// عناوین ستون‌های اکسل - هم برای خروجی و هم برای تشخیص هنگام ورودی استفاده می‌شن
const COL_TITLE = "عنوان تسک";
const COL_DATE = "تاریخ (YYYY-MM-DD)";
const COL_START = "ساعت شروع (HH:mm)";
const COL_END = "ساعت پایان (HH:mm)";
const COL_STATUS = "وضعیت";

// جدیدترین تسک (بر اساس تاریخ و ساعت شروع) اول لیست قرار می‌گیره
function sortTasksDesc(list: Task[]) {
  return [...list].sort((a, b) =>
    (b.date + b.startTime).localeCompare(a.date + a.startTime),
  );
}

function toMinutes(time: string) {
  const [h, m] = time.split(":").map(Number);
  return h * 60 + m;
}

function durationMinutes(start: string, end: string) {
  let diff = toMinutes(end) - toMinutes(start);
  if (diff < 0) diff += 24 * 60; // شیفتی که از نیمه‌شب رد می‌شه
  return diff;
}

function formatDuration(mins: number) {
  const h = Math.floor(mins / 60);
  const m = mins % 60;
  if (h === 0) return `${m} دقیقه`;
  if (m === 0) return `${h} ساعت`;
  return `${h} ساعت و ${m} دقیقه`;
}

function todayISO() {
  return new Date().toISOString().slice(0, 10);
}

function currentMonthKey() {
  return new Date().toISOString().slice(0, 7); // YYYY-MM
}

const MONTH_NAMES_FA = [
  "ژانویه",
  "فوریه",
  "مارس",
  "آوریل",
  "مه",
  "ژوئن",
  "ژوئیه",
  "اوت",
  "سپتامبر",
  "اکتبر",
  "نوامبر",
  "دسامبر",
];

function monthLabel(monthKey: string) {
  const [y, m] = monthKey.split("-").map(Number);
  return `${MONTH_NAMES_FA[m - 1]} ${y}`;
}

function isValidDateStr(s: string) {
  return /^\d{4}-\d{2}-\d{2}$/.test(s) && !isNaN(new Date(s).getTime());
}

function isValidTimeStr(s: string) {
  return /^\d{1,2}:\d{2}$/.test(s);
}

function normalizeTimeStr(s: string) {
  const [h, m] = s.split(":");
  return `${h.padStart(2, "0")}:${m.padStart(2, "0")}`;
}

// یک مقدار خام سلول اکسل (رشته، عدد سریال اکسل یا Date) رو به رشته YYYY-MM-DD تبدیل می‌کنه
function parseExcelDateCell(raw: unknown): string | null {
  if (raw instanceof Date) {
    return raw.toISOString().slice(0, 10);
  }
  if (typeof raw === "number") {
    // عدد سریال تاریخ اکسل
    const parsed = XLSX.SSF.parse_date_code(raw);
    if (!parsed) return null;
    const y = parsed.y,
      m = String(parsed.m).padStart(2, "0"),
      d = String(parsed.d).padStart(2, "0");
    return `${y}-${m}-${d}`;
  }
  if (typeof raw === "string") {
    const trimmed = raw.trim();
    return isValidDateStr(trimmed) ? trimmed : null;
  }
  return null;
}

// یک مقدار خام سلول اکسل رو به رشته HH:mm تبدیل می‌کنه
function parseExcelTimeCell(raw: unknown): string | null {
  if (raw instanceof Date) {
    return `${String(raw.getHours()).padStart(2, "0")}:${String(raw.getMinutes()).padStart(2, "0")}`;
  }
  if (typeof raw === "number") {
    // کسری از یک روز (مثلاً 0.375 = 09:00)
    const totalMinutes = Math.round(raw * 24 * 60);
    const h = Math.floor(totalMinutes / 60) % 24;
    const m = totalMinutes % 60;
    return `${String(h).padStart(2, "0")}:${String(m).padStart(2, "0")}`;
  }
  if (typeof raw === "string") {
    const trimmed = raw.trim();
    return isValidTimeStr(trimmed) ? normalizeTimeStr(trimmed) : null;
  }
  return null;
}

// یک مقدار خام سلول اکسل رو به وضعیت انجام/عدم‌انجام تبدیل می‌کنه؛ اگر خالی بود پیش‌فرض انجام‌شده در نظر گرفته می‌شه
function parseExcelStatusCell(raw: unknown): boolean {
  if (raw === undefined || raw === null || raw === "") return true;
  if (typeof raw === "boolean") return raw;
  if (typeof raw === "number") return raw !== 0;
  if (typeof raw === "string") {
    const s = raw.trim();
    if (s.includes("نشده")) return false;
    if (s.includes("شده")) return true;
    const lower = s.toLowerCase();
    if (["false", "no", "0", "خیر"].includes(lower)) return false;
    if (["true", "yes", "1", "بله"].includes(lower)) return true;
  }
  return true;
}

export default function TaskTracker() {
  const [tasks, setTasks] = useState<Task[]>([]);
  const [hydrated, setHydrated] = useState(false);

  const [title, setTitle] = useState("");
  const [date, setDate] = useState(todayISO);
  const [startTime, setStartTime] = useState("09:00");
  const [endTime, setEndTime] = useState("17:00");
  const [done, setDone] = useState(true);
  const [monthKey, setMonthKey] = useState(currentMonthKey);
  const [error, setError] = useState("");
  const [importMessage, setImportMessage] = useState<{
    type: "success" | "error";
    text: string;
  } | null>(null);
  const fileInputRef = useRef<HTMLInputElement>(null);

  // ویرایش تسک
  const [editingId, setEditingId] = useState<string | null>(null);
  const [editDraft, setEditDraft] = useState<EditDraft>({
    title: "",
    date: "",
    startTime: "",
    endTime: "",
  });
  const [editError, setEditError] = useState("");

  // بارگذاری از localStorage فقط یک‌بار، بعد از مانت شدن در مرورگر
  useEffect(() => {
    try {
      const raw = window.localStorage.getItem(STORAGE_KEY);
      if (raw) {
        const parsed = JSON.parse(raw) as Partial<Task>[];
        const normalized: Task[] = parsed.map((t) => ({
          id:
            t.id ??
            (typeof crypto !== "undefined" && crypto.randomUUID
              ? crypto.randomUUID()
              : String(Math.random())),
          title: t.title ?? "",
          date: t.date ?? todayISO(),
          startTime: t.startTime ?? "09:00",
          endTime: t.endTime ?? "17:00",
          done: t.done ?? true,
        }));
        setTasks(normalized);
      }
    } catch {
      // اگر داده خراب بود، نادیده می‌گیریم و از صفر شروع می‌کنیم
    }
    setHydrated(true);
  }, []);

  // ذخیره در localStorage با هر تغییر (بعد از اولین بارگذاری، تا آرایه خالی جای دیتای قبلی را نگیرد)
  useEffect(() => {
    if (!hydrated) return;
    window.localStorage.setItem(STORAGE_KEY, JSON.stringify(tasks));
  }, [tasks, hydrated]);

  function addTask() {
    if (!title.trim()) {
      setError("عنوان تسک را وارد کن");
      return;
    }
    if (!startTime || !endTime) {
      setError("ساعت شروع و پایان را مشخص کن");
      return;
    }
    if (durationMinutes(startTime, endTime) === 0) {
      setError("بازه زمانی معتبر نیست");
      return;
    }
    setError("");
    const newTask: Task = {
      id:
        typeof crypto !== "undefined" && crypto.randomUUID
          ? crypto.randomUUID()
          : String(Date.now()),
      title: title.trim(),
      date,
      startTime,
      endTime,
      done,
    };
    setTasks((prev) => sortTasksDesc([...prev, newTask]));
    setTitle("");
    setDone(true);
  }

  function removeTask(id: string) {
    setTasks((prev) => prev.filter((t) => t.id !== id));
    if (editingId === id) {
      setEditingId(null);
      setEditError("");
    }
  }

  function toggleDone(id: string) {
    setTasks((prev) =>
      prev.map((t) => (t.id === id ? { ...t, done: !t.done } : t)),
    );
  }

  function startEdit(t: Task) {
    setEditingId(t.id);
    setEditDraft({
      title: t.title,
      date: t.date,
      startTime: t.startTime,
      endTime: t.endTime,
    });
    setEditError("");
  }

  function cancelEdit() {
    setEditingId(null);
    setEditError("");
  }

  function saveEdit() {
    if (!editDraft.title.trim()) {
      setEditError("عنوان تسک را وارد کن");
      return;
    }
    if (!editDraft.startTime || !editDraft.endTime) {
      setEditError("ساعت شروع و پایان را مشخص کن");
      return;
    }
    if (durationMinutes(editDraft.startTime, editDraft.endTime) === 0) {
      setEditError("بازه زمانی معتبر نیست");
      return;
    }
    setTasks((prev) =>
      sortTasksDesc(
        prev.map((t) =>
          t.id === editingId
            ? {
                ...t,
                title: editDraft.title.trim(),
                date: editDraft.date,
                startTime: editDraft.startTime,
                endTime: editDraft.endTime,
              }
            : t,
        ),
      ),
    );
    setEditingId(null);
    setEditError("");
  }

  const availableMonths = useMemo(() => {
    const set = new Set(tasks.map((t) => t.date.slice(0, 7)));
    set.add(monthKey);
    return Array.from(set).sort();
  }, [tasks, monthKey]);

  const monthTasks = useMemo(
    () => sortTasksDesc(tasks.filter((t) => t.date.startsWith(monthKey))),
    [tasks, monthKey],
  );

  const monthTotalMinutes = useMemo(
    () =>
      monthTasks
        .filter((t) => t.done)
        .reduce((sum, t) => sum + durationMinutes(t.startTime, t.endTime), 0),
    [monthTasks],
  );

  const allTimeTotalMinutes = useMemo(
    () =>
      tasks
        .filter((t) => t.done)
        .reduce((sum, t) => sum + durationMinutes(t.startTime, t.endTime), 0),
    [tasks],
  );

  function shiftMonth(delta: number) {
    const [y, m] = monthKey.split("-").map(Number);
    const d = new Date(y, m - 1 + delta, 1);
    setMonthKey(
      `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}`,
    );
  }

  function clearAllData() {
    if (
      window.confirm(
        "همه‌ی تسک‌های ذخیره‌شده پاک بشن؟ این کار قابل بازگشت نیست.",
      )
    ) {
      setTasks([]);
    }
  }

  function tasksToSheetRows(list: Task[]) {
    return list.map((t) => ({
      [COL_TITLE]: t.title,
      [COL_DATE]: t.date,
      [COL_START]: t.startTime,
      [COL_END]: t.endTime,
      [COL_STATUS]: t.done ? "انجام شده" : "انجام نشده",
    }));
  }

  function downloadWorkbook(rows: Record<string, string>[], filename: string) {
    const sheet = XLSX.utils.json_to_sheet(rows);
    sheet["!cols"] = [
      { wch: 28 },
      { wch: 20 },
      { wch: 18 },
      { wch: 18 },
      { wch: 16 },
    ];
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, sheet, "تسک‌ها");
    XLSX.writeFile(workbook, filename);
  }

  function exportMonth() {
    if (monthTasks.length === 0) return;
    downloadWorkbook(tasksToSheetRows(monthTasks), `تسک‌های-${monthKey}.xlsx`);
  }

  function exportAll() {
    if (tasks.length === 0) return;
    downloadWorkbook(tasksToSheetRows(tasks), "همه-تسک‌ها.xlsx");
  }

  function downloadTemplate() {
    downloadWorkbook(
      [
        {
          [COL_TITLE]: "مثال: طراحی صفحه لندینگ",
          [COL_DATE]: "2026-06-05",
          [COL_START]: "09:00",
          [COL_END]: "13:30",
          [COL_STATUS]: "انجام شده",
        },
      ],
      "قالب-ثبت-تسک.xlsx",
    );
  }

  function handleImportClick() {
    fileInputRef.current?.click();
  }

  async function handleImportFile(e: React.ChangeEvent<HTMLInputElement>) {
    const file = e.target.files?.[0];
    if (!file) return;

    try {
      const buffer = await file.arrayBuffer();
      const workbook = XLSX.read(buffer, { type: "array" });
      const firstSheetName = workbook.SheetNames[0];
      const sheet = workbook.Sheets[firstSheetName];
      const rows = XLSX.utils.sheet_to_json<Record<string, unknown>>(sheet, {
        defval: "",
      });

      const imported: Task[] = [];
      let invalidCount = 0;

      for (const row of rows) {
        const rawTitle = row[COL_TITLE];
        const rawDate = row[COL_DATE];
        const rawStart = row[COL_START];
        const rawEnd = row[COL_END];

        const titleVal =
          typeof rawTitle === "string"
            ? rawTitle.trim()
            : String(rawTitle ?? "").trim();
        const dateVal = parseExcelDateCell(rawDate);
        const startVal = parseExcelTimeCell(rawStart);
        const endVal = parseExcelTimeCell(rawEnd);
        const doneVal = parseExcelStatusCell(row[COL_STATUS]);

        if (!titleVal || !dateVal || !startVal || !endVal) {
          invalidCount++;
          continue;
        }

        imported.push({
          id:
            typeof crypto !== "undefined" && crypto.randomUUID
              ? crypto.randomUUID()
              : `${Date.now()}-${imported.length}`,
          title: titleVal,
          date: dateVal,
          startTime: startVal,
          endTime: endVal,
          done: doneVal,
        });
      }

      if (imported.length === 0) {
        setImportMessage({
          type: "error",
          text: "هیچ ردیف معتبری پیدا نشد. از قالب اکسل استفاده کن.",
        });
        return;
      }

      setTasks((prev) => {
        const existingKeys = new Set(
          prev.map((t) => `${t.date}|${t.startTime}|${t.endTime}|${t.title}`),
        );
        const newOnes = imported.filter(
          (t) =>
            !existingKeys.has(
              `${t.date}|${t.startTime}|${t.endTime}|${t.title}`,
            ),
        );
        const merged = sortTasksDesc([...prev, ...newOnes]);
        setImportMessage({
          type: "success",
          text: `${newOnes.length} تسک اضافه شد${newOnes.length < imported.length ? ` (${imported.length - newOnes.length} مورد تکراری بود)` : ""}${invalidCount > 0 ? ` · ${invalidCount} ردیف نامعتبر رد شد` : ""}`,
        });
        return merged;
      });
    } catch {
      setImportMessage({
        type: "error",
        text: "خواندن فایل اکسل با خطا مواجه شد. فرمت فایل رو بررسی کن.",
      });
    } finally {
      if (fileInputRef.current) fileInputRef.current.value = "";
    }
  }

  return (
    <div
      dir="rtl"
      className="min-h-screen bg-[#050505] text-white font-sans selection:bg-violet-500/30"
    >
      {/* Background Grid Effect */}
      <div
        className="fixed inset-0 z-0 opacity-20 pointer-events-none"
        style={{
          backgroundImage:
            "linear-gradient(#333 1px, transparent 1px), linear-gradient(90deg, #333 1px, transparent 1px)",
          backgroundSize: "40px 40px",
        }}
      ></div>
      <div className="fixed inset-0 z-0 bg-[radial-gradient(circle_800px_at_50%_0%,#1e1b4b,transparent)] pointer-events-none"></div>
      <div className="relative z-10 max-w-6xl mx-auto px-4 py-12 space-y-10">
        <header className="text-center space-y-2">
          <span className="inline-flex items-center gap-2 text-xs px-3 py-1 rounded-full border border-violet-500/30 bg-violet-500/10 text-violet-300">
            ذخیره‌سازی محلی · بدون بک‌اند
          </span>
          <h1 className="text-3xl md:text-4xl font-bold bg-gradient-to-l from-violet-400 via-blue-400 to-cyan-300 bg-clip-text text-transparent pb-1">
            ثبت تسک‌های روزانه
          </h1>
          <p className="text-neutral-400 text-sm">
            عنوان تسک، ساعت شروع و پایان رو ثبت کن؛ همه‌چیز روی همین مرورگر و
            روی همین دستگاه ذخیره می‌مونه.
          </p>
        </header>
        <div className="grid grid-cols-1 lg:grid-cols-[320px_1fr_280px] gap-5 items-start">
          {/* فرم افزودن تسک - فیکس روی اسکرول صفحه */}
          <div className="bg-neutral-900/70 border border-neutral-800 rounded-2xl p-5 space-y-4 lg:sticky lg:top-6">
            <h2 className="font-semibold text-base text-neutral-200">
              افزودن تسک جدید
            </h2>

            <div className="space-y-3">
              <div>
                <label className="text-xs text-neutral-400 block mb-1.5">
                  عنوان تسک
                </label>
                <input
                  value={title}
                  onChange={(e) => setTitle(e.target.value)}
                  placeholder="مثلاً: طراحی صفحه لندینگ"
                  className="w-full bg-neutral-800/80 border border-neutral-700 rounded-lg px-3 py-2 text-sm outline-none focus:border-violet-500 transition"
                />
              </div>

              <div>
                <label className="text-xs text-neutral-400 block mb-1.5">
                  تاریخ
                </label>
                <input
                  type="date"
                  value={date}
                  onChange={(e) => setDate(e.target.value)}
                  dir="ltr"
                  // className="w-full bg-neutral-800/80 border border-neutral-700 rounded-lg px-3 py-2 text-sm text-center outline-none focus:border-violet-500 transition [color-scheme:dark] [&::-webkit-calendar-picker-indicator]:invert [&::-webkit-calendar-picker-indicator]:opacity-70"
                  className="w-full bg-neutral-800/80 border border-neutral-700 rounded-lg px-2 py-2 text-sm text-center outline-none focus:border-violet-500 transition [color-scheme:dark] appearance-none"
                />
              </div>

              <div className="grid grid-cols-2 gap-3">
                <div>
                  <label className="text-xs text-neutral-400 block mb-1.5">
                    ساعت شروع
                  </label>
                  <input
                    type="time"
                    value={startTime}
                    onChange={(e) => setStartTime(e.target.value)}
                    dir="ltr"
                    // className="w-full bg-neutral-800/80 border border-neutral-700 rounded-lg px-3 py-2 text-sm text-center outline-none focus:border-violet-500 transition [color-scheme:dark] [&::-webkit-calendar-picker-indicator]:invert [&::-webkit-calendar-picker-indicator]:opacity-70"
                    className="w-full bg-neutral-800/80 border border-neutral-700 rounded-lg px-1 py-2 text-sm text-center outline-none focus:border-violet-500 transition [color-scheme:dark] appearance-none"
                  />
                </div>
                <div>
                  <label className="text-xs text-neutral-400 block mb-1.5">
                    ساعت پایان
                  </label>
                  <input
                    type="time"
                    value={endTime}
                    onChange={(e) => setEndTime(e.target.value)}
                    dir="ltr"
                    // className="w-full bg-neutral-800/80 border border-neutral-700 rounded-lg px-3 py-2 text-sm text-center outline-none focus:border-violet-500 transition [color-scheme:dark] [&::-webkit-calendar-picker-indicator]:invert [&::-webkit-calendar-picker-indicator]:opacity-70"
                    className="w-full bg-neutral-800/80 border border-neutral-700 rounded-lg px-1 py-2 text-sm text-center outline-none focus:border-violet-500 transition [color-scheme:dark] appearance-none"
                  />
                </div>
              </div>

              <label className="flex items-center gap-2 text-xs text-neutral-300 cursor-pointer select-none">
                <input
                  type="checkbox"
                  checked={done}
                  onChange={(e) => setDone(e.target.checked)}
                  className="w-4 h-4 rounded accent-violet-500"
                />
                این تسک انجام شده
              </label>

              {error && <p className="text-xs text-red-400">{error}</p>}

              <button
                onClick={addTask}
                className="w-full py-2.5 rounded-lg bg-gradient-to-l from-violet-500 to-blue-500 text-sm font-medium hover:opacity-90 active:opacity-80 transition"
              >
                افزودن تسک
              </button>
            </div>
          </div>

          {/* سایدبار لیست تسک‌ها - بدون محدودیت اسکرول داخلی، با صفحه اسکرول می‌شه */}
          <div className="bg-neutral-900/70 border border-neutral-800 rounded-2xl p-5">
            <div className="flex items-center justify-between mb-4 flex-wrap gap-2">
              <h2 className="font-semibold text-base text-neutral-200">
                لیست تسک‌ها
              </h2>
              <div className="flex items-center gap-2 text-xs">
                <button
                  onClick={() => shiftMonth(-1)}
                  className="px-2.5 py-1.5 rounded-md bg-neutral-800 hover:bg-neutral-700 transition"
                >
                  ماه قبل
                </button>
                <select
                  value={monthKey}
                  onChange={(e) => setMonthKey(e.target.value)}
                  className="bg-neutral-800 border border-neutral-700 rounded-md px-2 py-1.5 text-neutral-200 outline-none"
                >
                  {availableMonths.map((mk) => (
                    <option key={mk} value={mk}>
                      {monthLabel(mk)}
                    </option>
                  ))}
                </select>
                <button
                  onClick={() => shiftMonth(1)}
                  className="px-2.5 py-1.5 rounded-md bg-neutral-800 hover:bg-neutral-700 transition"
                >
                  ماه بعد
                </button>
              </div>
            </div>

            {!hydrated ? (
              <p className="text-neutral-500 text-sm text-center py-10">
                در حال بارگذاری...
              </p>
            ) : monthTasks.length === 0 ? (
              <p className="text-neutral-500 text-sm text-center py-10">
                هنوز تسکی برای این ماه ثبت نشده
              </p>
            ) : (
              <ul className="space-y-2">
                {monthTasks.map((t) =>
                  editingId === t.id ? (
                    <li
                      key={t.id}
                      className="bg-neutral-800/60 border border-violet-600/40 rounded-lg p-4 space-y-3"
                    >
                      <div>
                        <label className="text-xs text-neutral-400 block mb-1">
                          عنوان تسک
                        </label>
                        <input
                          value={editDraft.title}
                          onChange={(e) =>
                            setEditDraft((d) => ({
                              ...d,
                              title: e.target.value,
                            }))
                          }
                          className="w-full bg-neutral-900/80 border border-neutral-700 rounded-lg px-3 py-2 text-sm outline-none focus:border-violet-500 transition"
                        />
                      </div>
                      <div className="grid grid-cols-3 gap-2">
                        <div>
                          <label className="text-xs text-neutral-400 block mb-1">
                            تاریخ
                          </label>
                          <input
                            type="date"
                            value={editDraft.date}
                            onChange={(e) =>
                              setEditDraft((d) => ({
                                ...d,
                                date: e.target.value,
                              }))
                            }
                            dir="ltr"
                            className="w-full bg-neutral-900/80 border border-neutral-700 rounded-lg px-2 py-1.5 text-xs text-center outline-none focus:border-violet-500 transition [color-scheme:dark] [&::-webkit-calendar-picker-indicator]:invert [&::-webkit-calendar-picker-indicator]:opacity-70"
                          />
                        </div>
                        <div>
                          <label className="text-xs text-neutral-400 block mb-1">
                            شروع
                          </label>
                          <input
                            type="time"
                            value={editDraft.startTime}
                            onChange={(e) =>
                              setEditDraft((d) => ({
                                ...d,
                                startTime: e.target.value,
                              }))
                            }
                            dir="ltr"
                            className="w-full bg-neutral-900/80 border border-neutral-700 rounded-lg px-2 py-1.5 text-xs text-center outline-none focus:border-violet-500 transition [color-scheme:dark] [&::-webkit-calendar-picker-indicator]:invert [&::-webkit-calendar-picker-indicator]:opacity-70"
                          />
                        </div>
                        <div>
                          <label className="text-xs text-neutral-400 block mb-1">
                            پایان
                          </label>
                          <input
                            type="time"
                            value={editDraft.endTime}
                            onChange={(e) =>
                              setEditDraft((d) => ({
                                ...d,
                                endTime: e.target.value,
                              }))
                            }
                            dir="ltr"
                            className="w-full bg-neutral-900/80 border border-neutral-700 rounded-lg px-2 py-1.5 text-xs text-center outline-none focus:border-violet-500 transition [color-scheme:dark] [&::-webkit-calendar-picker-indicator]:invert [&::-webkit-calendar-picker-indicator]:opacity-70"
                          />
                        </div>
                      </div>

                      {editError && (
                        <p className="text-xs text-red-400">{editError}</p>
                      )}

                      <div className="flex items-center gap-2 pt-1">
                        <button
                          onClick={saveEdit}
                          className="flex-1 py-1.5 rounded-lg bg-gradient-to-l from-violet-500 to-blue-500 text-xs font-medium hover:opacity-90 transition"
                        >
                          ذخیره
                        </button>
                        <button
                          onClick={cancelEdit}
                          className="flex-1 py-1.5 rounded-lg bg-neutral-700/70 hover:bg-neutral-700 text-xs font-medium transition"
                        >
                          انصراف
                        </button>
                      </div>
                    </li>
                  ) : (
                    <li
                      key={t.id}
                      className={`flex items-start justify-between gap-3 bg-neutral-800/50 border border-neutral-800 rounded-lg px-4 py-3 ${!t.done ? "opacity-60" : ""}`}
                    >
                      <div className="flex items-start gap-3 min-w-0 flex-1">
                        <input
                          type="checkbox"
                          checked={t.done}
                          onChange={() => toggleDone(t.id)}
                          title="انجام شده"
                          className="mt-1 w-4 h-4 rounded accent-violet-500 shrink-0 cursor-pointer"
                        />
                        <div className="min-w-0 flex-1">
                          <p className="font-medium text-sm break-words">
                            {t.title}
                          </p>
                          <p className="text-xs text-neutral-400 mt-0.5 break-words">
                            {t.date} · {t.startTime} تا {t.endTime} ·{" "}
                            {formatDuration(
                              durationMinutes(t.startTime, t.endTime),
                            )}
                            {!t.done && (
                              <span className="text-amber-400">
                                {" "}
                                · انجام نشده
                              </span>
                            )}
                          </p>
                        </div>
                      </div>
                      <div className="shrink-0 flex items-center gap-1">
                        <button
                          onClick={() => startEdit(t)}
                          title="ویرایش"
                          aria-label="ویرایش"
                          className="text-violet-400 hover:text-violet-300 p-1.5 rounded-md hover:bg-violet-500/10 transition"
                        >
                          <svg
                            xmlns="http://www.w3.org/2000/svg"
                            width="15"
                            height="15"
                            viewBox="0 0 24 24"
                            fill="none"
                            stroke="currentColor"
                            strokeWidth="2"
                            strokeLinecap="round"
                            strokeLinejoin="round"
                          >
                            <path d="M17 3a2.85 2.83 0 1 1 4 4L7.5 20.5 2 22l1.5-5.5Z" />
                            <path d="m15 5 4 4" />
                          </svg>
                        </button>
                        <button
                          onClick={() => removeTask(t.id)}
                          title="حذف"
                          aria-label="حذف"
                          className="text-red-400 hover:text-red-300 p-1.5 rounded-md hover:bg-red-500/10 transition"
                        >
                          <svg
                            xmlns="http://www.w3.org/2000/svg"
                            width="15"
                            height="15"
                            viewBox="0 0 24 24"
                            fill="none"
                            stroke="currentColor"
                            strokeWidth="2"
                            strokeLinecap="round"
                            strokeLinejoin="round"
                          >
                            <path d="M3 6h18" />
                            <path d="M8 6V4a2 2 0 0 1 2-2h4a2 2 0 0 1 2 2v2" />
                            <path d="M19 6v14a2 2 0 0 1-2 2H7a2 2 0 0 1-2-2V6" />
                            <path d="M10 11v6" />
                            <path d="M14 11v6" />
                          </svg>
                        </button>
                      </div>
                    </li>
                  ),
                )}
              </ul>
            )}
          </div>

          {/* کادر خلاصه - فیکس روی اسکرول صفحه */}
          <div className="bg-neutral-900/70 border border-neutral-800 rounded-2xl p-5 space-y-3 lg:sticky lg:top-6">
            <h2 className="font-semibold text-base text-neutral-200">خلاصه</h2>

            <div className="bg-gradient-to-br from-violet-900/40 to-blue-900/30 border border-violet-800/30 rounded-xl p-4 space-y-1">
              <p className="text-xs text-neutral-300">
                مجموع ساعت {monthLabel(monthKey)}
              </p>
              <p className="text-xl font-bold">
                {formatDuration(monthTotalMinutes)}
              </p>
            </div>

            <div className="bg-neutral-800/50 border border-neutral-800 rounded-xl p-4 space-y-1">
              <p className="text-xs text-neutral-400">تعداد تسک این ماه</p>
              <p className="text-lg font-semibold">{monthTasks.length}</p>
            </div>

            <div className="bg-neutral-800/50 border border-neutral-800 rounded-xl p-4 space-y-1">
              <p className="text-xs text-neutral-400">
                مجموع کل (همه‌ی ماه‌ها)
              </p>
              <p className="text-lg font-semibold">
                {formatDuration(allTimeTotalMinutes)}
              </p>
            </div>

            <div className="bg-neutral-800/50 border border-neutral-800 rounded-xl p-4 space-y-2.5">
              <p className="text-xs text-neutral-400">خروجی و ورودی اکسل</p>

              <button
                onClick={exportMonth}
                disabled={monthTasks.length === 0}
                className="w-full py-2 rounded-lg bg-neutral-700/70 hover:bg-neutral-700 disabled:opacity-40 disabled:cursor-not-allowed text-xs font-medium transition"
              >
                خروجی اکسل {monthLabel(monthKey)}
              </button>

              <button
                onClick={exportAll}
                disabled={tasks.length === 0}
                className="w-full py-2 rounded-lg bg-neutral-700/70 hover:bg-neutral-700 disabled:opacity-40 disabled:cursor-not-allowed text-xs font-medium transition"
              >
                خروجی اکسل کل تاریخچه
              </button>

              <div className="h-px bg-neutral-700/60 my-1" />

              <button
                onClick={handleImportClick}
                className="w-full py-2 rounded-lg bg-gradient-to-l from-emerald-600/80 to-teal-600/80 hover:opacity-90 text-xs font-medium transition"
              >
                ورود دیتای ماه‌های گذشته از اکسل
              </button>
              <input
                ref={fileInputRef}
                type="file"
                accept=".xlsx,.xls"
                onChange={handleImportFile}
                className="hidden"
              />

              <button
                onClick={downloadTemplate}
                className="w-full text-xs text-neutral-400 hover:text-neutral-200 py-1 transition"
              >
                دانلود قالب اکسل خالی
              </button>

              {importMessage && (
                <p
                  className={`text-xs ${importMessage.type === "success" ? "text-emerald-400" : "text-red-400"}`}
                >
                  {importMessage.text}
                </p>
              )}
            </div>

            <button
              onClick={clearAllData}
              className="w-full text-xs text-neutral-500 hover:text-red-400 py-2 transition"
            >
              پاک کردن کامل اطلاعات
            </button>
          </div>
        </div>
      </div>
    </div>
  );
}
