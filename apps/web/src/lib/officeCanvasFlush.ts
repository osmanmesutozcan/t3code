/** Longest a send waits for canvases to save, so an unreachable Office never blocks the message. */
const FLUSH_LIMIT_MS = 3_000;

type Flush = () => Promise<void>;

const openCanvases = new Set<Flush>();
const lastSaves = new Set<Promise<void>>();

/** For an open canvas editor. The returned cleanup still saves, and a send waits for that too. */
export function registerOfficeCanvasFlush(flush: Flush): () => void {
  openCanvases.add(flush);
  return () => {
    if (!openCanvases.delete(flush)) return;
    const save: Promise<void> = flush()
      .catch(() => {})
      .finally(() => lastSaves.delete(save));
    lastSaves.add(save);
  };
}

/**
 * Saves the edits of every open canvas, so an agent reads what the user sees. Null when there is
 * nothing to wait for. Never rejects: the canvas itself reports an edit it could not save.
 */
export function flushOfficeCanvases(): Promise<void> | null {
  if (openCanvases.size === 0 && lastSaves.size === 0) return null;
  const saves = [...lastSaves, ...Array.from(openCanvases, async (flush) => flush())];
  return new Promise((resolve) => {
    const timer = setTimeout(resolve, FLUSH_LIMIT_MS);
    void Promise.allSettled(saves).then(() => {
      clearTimeout(timer);
      resolve();
    });
  });
}
