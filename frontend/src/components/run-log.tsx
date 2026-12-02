import { memo, useLayoutEffect, useRef } from "react";

// Unrelated dialog/status changes do not rebuild long logs. Follow new output only
// while the user is at the bottom, so reviewing earlier messages isn't interrupted.
export const RunLog = memo(function RunLog({ lines }: { lines: string[] }) {
  const viewport = useRef<HTMLDivElement>(null);
  const follow = useRef(true);
  useLayoutEffect(() => {
    const node = viewport.current;
    if (node && follow.current) node.scrollTop = node.scrollHeight;
  }, [lines]);
  return (
    <div ref={viewport} role="region" aria-label="Run log" tabIndex={0}
      className="h-full overflow-auto rounded-md border border-border bg-muted/30 p-3"
      onScroll={event => {
        const node = event.currentTarget;
        follow.current = node.scrollHeight - node.scrollTop - node.clientHeight < 32;
      }}>
      <pre className="whitespace-pre-wrap break-words font-mono text-xs leading-5 text-foreground">{lines.join("\n")}</pre>
    </div>
  );
});
