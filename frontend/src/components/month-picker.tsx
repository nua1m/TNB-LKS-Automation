import { useEffect, useRef, useState } from "react";

import { cn } from "@/lib/utils";

const monthNames = Array.from({ length: 12 }, (_, month) =>
  new Date(2020, month, 1).toLocaleDateString("en-MY", { month: "short" }),
);

export function MonthPicker({ value, onChange }: { value: string; onChange: (month: string) => void }) {
  const [year, setYear] = useState(Number(value.slice(0, 4)));
  const [open, setOpen] = useState(false);
  const root = useRef<HTMLDivElement>(null);
  const trigger = useRef<HTMLButtonElement>(null);
  const today = new Date();
  const currentYear = today.getFullYear();
  const currentMonth = today.getMonth();
  const selectedYear = Number(value.slice(0, 4));
  const selectedMonth = Number(value.slice(5, 7)) - 1;
  const label = new Date(selectedYear, selectedMonth, 1).toLocaleDateString("en-MY", {
    month: "long", year: "numeric",
  });

  useEffect(() => {
    if (!open) return;
    const dismissOnOutsideClick = (event: PointerEvent) => {
      if (!root.current?.contains(event.target as Node)) setOpen(false);
    };
    const dismissOnEscape = (event: KeyboardEvent) => {
      if (event.key === "Escape") {
        setOpen(false);
        trigger.current?.focus();
      }
    };
    document.addEventListener("pointerdown", dismissOnOutsideClick);
    document.addEventListener("keydown", dismissOnEscape);
    return () => {
      document.removeEventListener("pointerdown", dismissOnOutsideClick);
      document.removeEventListener("keydown", dismissOnEscape);
    };
  }, [open]);

  return <div ref={root} className="relative">
    <button ref={trigger} type="button" aria-label="Activity month" aria-haspopup="true" aria-expanded={open}
      onClick={() => { setYear(selectedYear); setOpen(!open); }}
      className={cn("flex h-9 w-[190px] items-center gap-2 rounded-md border border-primary/10 bg-secondary px-3 text-sm font-medium text-secondary-foreground hover:bg-blue-100 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-ring focus-visible:ring-offset-2", open && "border-primary/40")}>
      <svg aria-hidden="true" className="h-4 w-4 shrink-0 text-muted-foreground" viewBox="0 0 20 20" fill="none" stroke="currentColor" strokeWidth="1.5">
        <rect x="2.5" y="4" width="15" height="13" rx="2" /><path d="M6 2.5v3M14 2.5v3M2.5 8h15" strokeLinecap="round" />
      </svg>
      <span className="flex-1 text-left">{label}</span>
      <svg aria-hidden="true" className="h-4 w-4 shrink-0 text-muted-foreground" viewBox="0 0 20 20" fill="none" stroke="currentColor" strokeWidth="1.7"><path d="m5 7.5 5 5 5-5" strokeLinecap="round" strokeLinejoin="round" /></svg>
    </button>
    {open && <div role="group" aria-label="Choose month" className="absolute left-0 top-[calc(100%+6px)] z-30 w-[278px] rounded-lg border border-border bg-card p-3">
      <div className="flex items-center justify-between border-b border-border pb-2">
        <button type="button" aria-label="Previous year" onClick={() => setYear(year - 1)}
          className="flex h-8 w-8 items-center justify-center rounded-md text-muted-foreground hover:bg-muted hover:text-foreground focus-visible:ring-2 focus-visible:ring-ring">
          <svg aria-hidden="true" className="h-4 w-4" viewBox="0 0 20 20" fill="none" stroke="currentColor" strokeWidth="1.7"><path d="m12 5-5 5 5 5" strokeLinecap="round" strokeLinejoin="round" /></svg>
        </button>
        <span className="text-sm font-semibold tabular-nums">{year}</span>
        <button type="button" aria-label="Next year" disabled={year >= currentYear} onClick={() => setYear(year + 1)}
          className="flex h-8 w-8 items-center justify-center rounded-md text-muted-foreground hover:bg-muted hover:text-foreground focus-visible:ring-2 focus-visible:ring-ring disabled:cursor-not-allowed disabled:opacity-30">
          <svg aria-hidden="true" className="h-4 w-4" viewBox="0 0 20 20" fill="none" stroke="currentColor" strokeWidth="1.7"><path d="m8 5 5 5-5 5" strokeLinecap="round" strokeLinejoin="round" /></svg>
        </button>
      </div>
      <div className="mt-3 grid grid-cols-3 gap-1">
        {monthNames.map((month, index) => <button type="button" key={index} disabled={year === currentYear && index > currentMonth}
          aria-label={`${month} ${year}`} aria-pressed={year === selectedYear && index === selectedMonth}
          onClick={() => { onChange(`${year}-${String(index + 1).padStart(2, "0")}`); setOpen(false); trigger.current?.focus(); }}
          className={cn("h-9 rounded-md text-sm hover:bg-muted focus-visible:ring-2 focus-visible:ring-ring disabled:cursor-not-allowed disabled:opacity-30", year === selectedYear && index === selectedMonth && "bg-primary text-primary-foreground hover:bg-primary")}>{month}</button>)}
      </div>
      <div className="mt-3 border-t border-border pt-2">
        <button type="button" onClick={() => { onChange(`${currentYear}-${String(currentMonth + 1).padStart(2, "0")}`); setOpen(false); trigger.current?.focus(); }}
          className="h-8 w-full rounded-md text-xs font-medium hover:bg-muted focus-visible:ring-2 focus-visible:ring-ring">Jump to current month</button>
      </div>
    </div>}
  </div>;
}
