import { isEditableFocused } from "./editableFocus";
import { isElementOfAnyWindow } from "./ownerWindow";

/** On the panel around the editor, so its popups count as part of it. */
export const OFFICE_CANVAS_PANEL_ATTRIBUTE = "data-office-canvas-panel";

const CANVAS_CHORD_KEYS: ReadonlySet<string> = new Set(["z", "d", "a", "0", "=", "+", "-"]);

/** Undo, duplicate, select all and zoom belong to the canvas editor while it has focus. */
export function officeCanvasTakesKey(event: KeyboardEvent): boolean {
  if (!(event.metaKey || event.ctrlKey) || event.altKey) return false;
  if (!CANVAS_CHORD_KEYS.has(event.key.toLowerCase())) return false;
  return (
    isElementOfAnyWindow(event.target) &&
    event.target.closest("[data-canvas-editor]") !== null &&
    !isEditableFocused(event.target)
  );
}
