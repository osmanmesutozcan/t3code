import * as Schema from "effect/Schema";

import { useLocalStorage } from "./hooks/useLocalStorage";

export const SIDEBAR_PINNED_STORAGE_KEY = "chat_thread_sidebar_pinned";

/** A pinned main sidebar sits beside the page; an unpinned one opens over it. */
export function useSidebarPinned() {
  return useLocalStorage(SIDEBAR_PINNED_STORAGE_KEY, false, Schema.Boolean);
}
