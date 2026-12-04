import { useState } from "react";

import { Button } from "@/components/ui/button";
import { Dialog, DialogContent, DialogDescription, DialogFooter, DialogHeader, DialogTitle } from "@/components/ui/dialog";
import { cn } from "@/lib/utils";

function localDate(value: string) {
  const [year, month, day] = value.split("-").map(Number);
  return new Date(year, month - 1, day);
}

function isoDate(value: Date) {
  return `${value.getFullYear()}-${String(value.getMonth() + 1).padStart(2, "0")}-${String(value.getDate()).padStart(2, "0")}`;
}

export function PaymentDatePicker({ value, onChange, disabled }: {
  value: string;
  onChange: (value: string) => void;
  disabled?: boolean;
}) {
  const [open, setOpen] = useState(false);
  const [cursor, setCursor] = useState(() => localDate(value || isoDate(new Date())));
  const selected = value ? localDate(value) : null;
  const year = cursor.getFullYear();
  const month = cursor.getMonth();
  const offset = (new Date(year, month, 1).getDay() + 6) % 7;
  const days = new Date(year, month + 1, 0).getDate();
  const cells = Math.ceil((offset + days) / 7) * 7;
  const today = isoDate(new Date());

  return <>
    <button type="button" aria-label="Payment date" aria-haspopup="dialog" disabled={disabled}
      onClick={() => { setCursor(localDate(value || today)); setOpen(true); }}
      className="flex h-9 w-full items-center justify-between gap-2 rounded-md border border-primary/10 bg-secondary px-3 text-left text-sm font-medium text-secondary-foreground hover:bg-blue-100 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-ring focus-visible:ring-offset-2 disabled:cursor-not-allowed disabled:opacity-50">
      <span>{selected ? selected.toLocaleDateString("en-MY", { day: "numeric", month: "short", year: "numeric" }) : "Choose date"}</span>
      <svg aria-hidden="true" className="h-4 w-4 shrink-0 text-muted-foreground" viewBox="0 0 20 20" fill="none" stroke="currentColor" strokeWidth="1.5">
        <rect x="2.5" y="4" width="15" height="13" rx="2" /><path d="M6 2.5v3M14 2.5v3M2.5 8h15" strokeLinecap="round" />
      </svg>
    </button>
    <Dialog open={open} onOpenChange={setOpen}>
      <DialogContent className="max-w-[330px] gap-3 p-4">
        <DialogHeader>
          <DialogTitle>Payment date</DialogTitle>
          <DialogDescription>Choose the date printed on the payslips.</DialogDescription>
        </DialogHeader>
        <div className="flex items-center justify-between border-b border-border pb-2">
          <button type="button" aria-label="Previous month" onClick={() => setCursor(new Date(year, month - 1, 1))}
            className="flex h-8 w-8 items-center justify-center rounded-md text-muted-foreground hover:bg-muted hover:text-foreground focus-visible:ring-2 focus-visible:ring-ring">
            <svg aria-hidden="true" className="h-4 w-4" viewBox="0 0 20 20" fill="none" stroke="currentColor" strokeWidth="1.7"><path d="m12 5-5 5 5 5" strokeLinecap="round" strokeLinejoin="round" /></svg>
          </button>
          <span className="text-sm font-semibold">{cursor.toLocaleDateString("en-MY", { month: "long", year: "numeric" })}</span>
          <button type="button" aria-label="Next month" onClick={() => setCursor(new Date(year, month + 1, 1))}
            className="flex h-8 w-8 items-center justify-center rounded-md text-muted-foreground hover:bg-muted hover:text-foreground focus-visible:ring-2 focus-visible:ring-ring">
            <svg aria-hidden="true" className="h-4 w-4" viewBox="0 0 20 20" fill="none" stroke="currentColor" strokeWidth="1.7"><path d="m8 5 5 5-5 5" strokeLinecap="round" strokeLinejoin="round" /></svg>
          </button>
        </div>
        <div className="grid grid-cols-7 gap-1 text-center">
          {["Mo", "Tu", "We", "Th", "Fr", "Sa", "Su"].map((day) => <span key={day} className="py-1 text-xs text-muted-foreground">{day}</span>)}
          {Array.from({ length: cells }, (_, index) => {
            const day = index - offset + 1;
            if (day < 1 || day > days) return <span key={index} />;
            const date = isoDate(new Date(year, month, day));
            return <button type="button" key={index} aria-label={`${day} ${cursor.toLocaleDateString("en-MY", { month: "long", year: "numeric" })}`}
              aria-pressed={date === value} onClick={() => { onChange(date); setOpen(false); }}
              className={cn("h-9 rounded-md text-sm hover:bg-muted focus-visible:ring-2 focus-visible:ring-ring", date === today && "border border-input", date === value && "border-transparent bg-primary text-primary-foreground hover:bg-primary")}>{day}</button>;
          })}
        </div>
        <DialogFooter className="flex-row justify-between gap-2 border-t border-border pt-3">
          <Button variant="secondary" size="sm" onClick={() => { onChange(today); setOpen(false); }}>Today</Button>
          <Button variant="secondary" size="sm" onClick={() => setOpen(false)}>Cancel</Button>
        </DialogFooter>
      </DialogContent>
    </Dialog>
  </>;
}
