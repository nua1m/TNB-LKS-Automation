export function acceptBridgeEvent(seen: Set<string>, eventId?: string): boolean {
  if (!eventId) return true;
  if (seen.has(eventId)) return false;
  seen.add(eventId);
  if (seen.size > 10000) seen.delete(seen.values().next().value!);
  return true;
}
