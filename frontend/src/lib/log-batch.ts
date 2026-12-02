// Coalesce bursts without dropping messages or delaying completion/failure events.
export function createLogBatch<T>(deliver: (events: T[]) => void, delay = 50) {
  let pending: T[] = [];
  let timer: ReturnType<typeof setTimeout> | undefined;
  const flush = () => {
    clearTimeout(timer);
    timer = undefined;
    if (!pending.length) return;
    const events = pending;
    pending = [];
    deliver(events);
  };
  return {
    push(event: T) {
      pending.push(event);
      if (timer === undefined) timer = setTimeout(flush, delay);
    },
    flush,
    cancel() {
      clearTimeout(timer);
      timer = undefined;
      pending = [];
    },
  };
}
