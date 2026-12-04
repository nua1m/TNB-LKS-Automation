import { useEffect, useRef, useState } from "react";

import { cn } from "@/lib/utils";

const actions = [
  { value: "all", label: "All actions" },
  { value: "lks", label: "Create LKS" },
  { value: "payslip", label: "Payslips" },
  { value: "merge", label: "Combine LKS" },
  { value: "pdf", label: "Export PDFs" },
];

export function ActionPicker({ value, onChange }: { value: string; onChange: (action: string) => void }) {
  const [open, setOpen] = useState(false);
  const root = useRef<HTMLDivElement>(null);
  const trigger = useRef<HTMLButtonElement>(null);
  const selected = actions.find(action => action.value === value) || actions[0];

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
    <button ref={trigger} type="button" aria-label="Activity type" aria-haspopup="true" aria-expanded={open}
      onClick={() => setOpen(!open)}
      className={cn("flex h-9 w-[160px] items-center gap-2 rounded-md border border-primary/10 bg-secondary px-3 text-sm font-medium text-secondary-foreground hover:bg-blue-100 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-ring focus-visible:ring-offset-2", open && "border-primary/40")}>
      <svg aria-hidden="true" className="h-4 w-4 shrink-0 text-muted-foreground" viewBox="0 0 20 20" fill="none" stroke="currentColor" strokeWidth="1.5">
        <path d="M3 4h14l-5.5 6v5l-3 1v-6L3 4Z" strokeLinejoin="round" />
      </svg>
      <span className="min-w-0 flex-1 truncate text-left">{selected.label}</span>
      <svg aria-hidden="true" className="h-4 w-4 shrink-0 text-muted-foreground" viewBox="0 0 20 20" fill="none" stroke="currentColor" strokeWidth="1.7"><path d="m5 7.5 5 5 5-5" strokeLinecap="round" strokeLinejoin="round" /></svg>
    </button>
    {open && <div role="group" aria-label="Choose action" className="absolute left-0 top-[calc(100%+6px)] z-30 w-[210px] rounded-lg border border-border bg-card p-2">
      <p className="border-b border-border px-2 pb-2 pt-1 text-xs font-medium text-muted-foreground">Filter runs</p>
      <div className="mt-1 space-y-0.5">
        {actions.map(action => <button type="button" key={action.value} aria-pressed={value === action.value}
          onClick={() => { onChange(action.value); setOpen(false); trigger.current?.focus(); }}
          className={cn("flex h-9 w-full items-center justify-between rounded-md px-2.5 text-left text-sm hover:bg-muted focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-ring", value === action.value && "bg-primary text-primary-foreground hover:bg-primary") }>
          <span>{action.label}</span>
          {value === action.value && <svg aria-hidden="true" className="h-4 w-4" viewBox="0 0 20 20" fill="none" stroke="currentColor" strokeWidth="1.8"><path d="m4.5 10 3.5 3.5 7.5-7.5" strokeLinecap="round" strokeLinejoin="round" /></svg>}
        </button>)}
      </div>
    </div>}
  </div>;
}
