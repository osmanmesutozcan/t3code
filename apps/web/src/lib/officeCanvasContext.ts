import type { ScopedThreadRef } from "@t3tools/contracts";

import type { ReviewCommentContext } from "../reviewCommentContext";
import { useRightPanelStore } from "../rightPanelStore";

// Kept free of `@office/*` imports: chips and the composer load with the app, the editor does not.
const SECTION_PREFIX = "office-canvas:";

/** The parts of Office's `CanvasCitation` a chip needs. */
export interface OfficeCanvasCitation {
  readonly canvasSlug: string;
  readonly canvasTitle: string;
  readonly pageId: string;
  readonly nodeId?: string | undefined;
  readonly label: string;
  readonly comment?: string | undefined;
  readonly commentThreadId?: string | undefined;
}

export function isOfficeCanvasContext(comment: { readonly sectionId: string }): boolean {
  return comment.sectionId.startsWith(SECTION_PREFIX);
}

/**
 * A canvas citation as a review comment, the context kind every T3 server already passes to its
 * agent. Citing the same node again replaces its chip instead of adding a second one.
 */
export function officeCanvasReviewComment(
  citation: OfficeCanvasCitation,
  agentText: string,
): ReviewCommentContext {
  const target = citation.commentThreadId ?? citation.nodeId ?? citation.pageId;
  return {
    id: `${SECTION_PREFIX}${citation.canvasSlug}:${target}`,
    sectionId: `${SECTION_PREFIX}${citation.canvasSlug}`,
    // oxlint-disable-next-line t3code/no-untranslated-copy -- stored for the agent; the chip translates it
    sectionTitle: "Office canvas",
    filePath: citation.canvasTitle || citation.canvasSlug,
    startIndex: 0,
    endIndex: 0,
    rangeLabel: citation.label,
    text: citation.comment ?? "",
    diff: agentText,
    fenceLanguage: "xml",
  };
}

/** Reads back what a citation points at. The record has no fields for it, only the agent's text. */
export function citedOfficeCanvasNode(comment: {
  readonly sectionId: string;
  readonly diff: string;
}): { canvasSlug: string; nodeId: string | null; heading: string | null } {
  const node = new DOMParser()
    .parseFromString(comment.diff, "text/html")
    .querySelector("selected_canvas_node");
  return {
    canvasSlug: comment.sectionId.slice(SECTION_PREFIX.length),
    nodeId: node?.getAttribute("node_id") ?? null,
    heading: node?.getAttribute("heading")?.replaceAll(" > ", " › ") ?? null,
  };
}

/** Opens a canvas in the thread's right panel, at a node of it if one is given. */
export function openOfficeCanvas(
  threadRef: ScopedThreadRef,
  canvasSlug: string,
  nodeId: string | null,
): void {
  const panels = useRightPanelStore.getState();
  panels.open(threadRef, "office");
  panels.setOfficeCanvas(threadRef, canvasSlug);
  if (nodeId === null) return;
  // The editor moves only when its focus changes, so one opened at this node before needs a
  // render without it first.
  setTimeout(() => panels.setOfficeCanvas(threadRef, canvasSlug, nodeId));
}
