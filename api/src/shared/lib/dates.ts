// Deliberately uses local getters (.getDate()/.getMonth()), not UTC — some
// stored dates (anything the legacy pre-migration app wrote) are local
// Romania midnight saved as UTC without conversion (e.g. "...T21:00:00Z" for
// what's really the next day locally). Reading them back with local getters
// undoes that, IF the process's own local timezone is also Romania's — which
// it isn't by default on Container Apps (Linux containers default to UTC).
// The container's `api` service therefore needs the env var
// TZ=Europe/Bucharest set (not tracked in this repo — no IaC defines this
// container app, it's provisioned imperatively via `az`) for this file to
// format dates correctly; without it, every date this function touches comes
// out one day early for any request the legacy app originally created.
/** Formats a date as dd/mm/yyyy for user-facing messages. */
export function formatDate(date: Date | string): string {
    const d = typeof date === "string" ? new Date(date) : date;
    const dd = String(d.getDate()).padStart(2, "0");
    const mm = String(d.getMonth() + 1).padStart(2, "0");
    const yyyy = d.getFullYear();
    return `${dd}/${mm}/${yyyy}`;
}

/** Formats a date as dd/mm/yyyy HH:mm for signature-style timestamps. */
export function formatDateTime(date: Date | string): string {
    const d = typeof date === "string" ? new Date(date) : date;
    const hh = String(d.getHours()).padStart(2, "0");
    const min = String(d.getMinutes()).padStart(2, "0");
    return `${formatDate(d)} ${hh}:${min}`;
}

/** Last year / current year / next year — the shared "recent enough to show" window used across lists (holidays, leave requests). */
export function getRelevantYears(): Set<number> {
    const currentYear = new Date().getFullYear();
    return new Set([currentYear - 1, currentYear, currentYear + 1]);
}

/**
 * Calendar day ("YYYY-MM-DD") of a date this app stores or receives. The app
 * writes dates as UTC midnight of the calendar day (e.g. "2027-01-06T00:00:00Z",
 * which is also what the web form sends), so the first 10 characters ARE the
 * day — independent of the process timezone. LR_HolidaySetup was normalised to
 * this format on 2026-12-03; the legacy local-midnight-as-UTC rows described at
 * the top of this file no longer exist there.
 */
export function toDateKey(value: string | Date): string {
    return (typeof value === "string" ? value : value.toISOString()).slice(0, 10);
}

/**
 * Number of leave days a request consumes: every day from start to end
 * (inclusive) that is neither a Saturday/Sunday nor a legal holiday.
 * `holidayDateKeys` holds "YYYY-MM-DD" keys (see toDateKey). Counts in UTC on
 * the calendar-day keys so the result doesn't depend on the container's TZ.
 */
export function countLeaveDays(start: string | Date, end: string | Date, holidayDateKeys: ReadonlySet<string>): number {
    const last = Date.parse(`${toDateKey(end)}T00:00:00Z`);
    let count = 0;
    for (let t = Date.parse(`${toDateKey(start)}T00:00:00Z`); t <= last; t += 86_400_000) {
        const weekday = new Date(t).getUTCDay();
        if (weekday === 0 || weekday === 6) continue;
        if (holidayDateKeys.has(new Date(t).toISOString().slice(0, 10))) continue;
        count++;
    }
    return count;
}
