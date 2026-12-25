import {
  CanvasOfflineState,
  DocumentIconTile,
  formatCanvasCitationsForAgent,
  OfficeCanvas,
  OfficeCanvasProvider,
  useCanvasConnection,
  useOfficeCanvases,
  type CanvasCitation,
} from "@office/canvas-react";
import { buildNodeCitations } from "@office/canvas-core/citations";
import type { DocumentDetail } from "@office/canvas-core/types";
import type { ScopedThreadRef } from "@t3tools/contracts";
import {
  COMPOSER_CONTEXT_CLIPBOARD_MIME,
  encodeComposerContextFragment,
} from "@t3tools/shared/composerContextClipboard";
import { formatComposerContextReference } from "@t3tools/shared/composerContextReferences";
import { T, useGT } from "gt-react";
import { PinIcon } from "lucide-react";
import { type ClipboardEvent, useEffect, useRef, useState } from "react";

import { COMPOSER_TEXT_CLIPBOARD_MIME } from "~/components/composerInlineTokenPaste";
import { RelativeTime } from "~/components/RelativeTime";
import { RenderErrorBoundary } from "~/components/RenderErrorBoundary";
import { Button } from "~/components/ui/button";
import { Input } from "~/components/ui/input";
import { Spinner } from "~/components/ui/spinner";
import { toastManager } from "~/components/ui/toast";
import { type DraftId, useComposerDraftStore } from "~/composerDraftStore";
import { useTheme } from "~/hooks/useTheme";
import { reviewCommentContextRecord } from "~/lib/composerContextRecords";
import { isEditableFocused } from "~/lib/editableFocus";
import { officeCanvasReviewComment } from "~/lib/officeCanvasContext";
import { registerOfficeCanvasFlush } from "~/lib/officeCanvasFlush";
import { OFFICE_CANVAS_PANEL_ATTRIBUTE } from "~/lib/officeCanvasKeys";
import { useRightPanelStore } from "~/rightPanelStore";
import { officeClient } from "./officeClient";

type OfficeCanvasSummary = ReturnType<typeof useOfficeCanvases>["canvases"][number];

/** Pinned canvases first, then the ones edited last. */
function matchingCanvases(canvases: ReadonlyArray<OfficeCanvasSummary>, query: string) {
  const words = query.toLowerCase().split(/\s+/).filter(Boolean);
  return canvases
    .filter((canvas) => {
      const text = `${canvas.title} ${canvas.slug} ${canvas.projectName ?? ""}`.toLowerCase();
      return words.every((word) => text.includes(word));
    })
    .toSorted(
      (a, b) => Number(b.pinned) - Number(a.pinned) || b.updatedAt.localeCompare(a.updatedAt),
    );
}

function OfficeCanvasPicker(props: { onOpen: (slug: string) => void }) {
  const gt = useGT();
  const [query, setQuery] = useState("");
  const { canvases, status, refresh } = useOfficeCanvases();
  const { state, isOffline, reconnect } = useCanvasConnection();

  if (canvases.length === 0) {
    if (status === "error" || isOffline) {
      return (
        <div className="flex h-full items-center justify-center p-4">
          <CanvasOfflineState
            baseUrl={officeClient.baseUrl}
            isRetrying={state === "connecting"}
            onRetry={() => {
              reconnect();
              void refresh();
            }}
          />
        </div>
      );
    }
    return (
      <div className="flex h-full items-center justify-center p-4 text-sm text-muted-foreground">
        {status === "loading" ? <Spinner /> : <T>No canvases in Office yet.</T>}
      </div>
    );
  }

  const matches = matchingCanvases(canvases, query);
  return (
    <div className="flex h-full min-h-0 flex-col text-foreground">
      <div className="shrink-0 border-b p-2">
        <Input
          size="sm"
          type="search"
          value={query}
          placeholder={gt`Search canvases`}
          aria-label={gt`Search canvases`}
          onChange={(event) => setQuery(event.currentTarget.value)}
          onKeyDown={(event) => {
            const first = matches[0];
            if (event.key !== "Enter" || event.nativeEvent.isComposing || !first) return;
            event.preventDefault();
            props.onOpen(first.slug);
          }}
        />
      </div>
      {matches.length === 0 ? (
        <p className="p-6 text-center text-sm text-muted-foreground">
          <T>No matching canvases.</T>
        </p>
      ) : (
        <ul className="min-h-0 flex-1 overflow-y-auto p-1.5">
          {matches.map((canvas) => (
            <li key={canvas.id}>
              <button
                type="button"
                className="flex w-full items-center gap-2.5 rounded-md px-2 py-1.5 text-start outline-none hover:bg-accent focus-visible:ring-2 focus-visible:ring-ring focus-visible:ring-inset"
                onClick={() => props.onOpen(canvas.slug)}
              >
                <DocumentIconTile icon={canvas.icon} color={canvas.color} />
                <span className="min-w-0 flex-1">
                  <span dir="auto" className="block truncate text-sm">
                    {canvas.title}
                  </span>
                  <span className="block truncate text-xs text-muted-foreground">
                    {canvas.projectName ? `${canvas.projectName} · ` : null}
                    <RelativeTime timestamp={canvas.updatedAt} />
                  </span>
                </span>
                {canvas.pinned ? (
                  <PinIcon aria-hidden className="size-3.5 shrink-0 text-muted-foreground" />
                ) : null}
              </button>
            </li>
          ))}
        </ul>
      )}
    </div>
  );
}

/** The chip carries the comment, so the agent must not read it a second time. */
function chipOf(citation: CanvasCitation) {
  const { comment: _comment, ...node } = citation;
  return officeCanvasReviewComment(citation, formatCanvasCitationsForAgent([node]));
}

/** Chips for a T3 composer, and text that names the nodes for anywhere else. */
function writeCitationsToClipboard(
  clipboardData: DataTransfer,
  citations: ReadonlyArray<CanvasCitation>,
  threadRef: ScopedThreadRef,
): boolean {
  if (citations.length === 0) return false;
  const records = citations.map((citation) => reviewCommentContextRecord(chipOf(citation)));
  const fragment = encodeComposerContextFragment({
    version: 1,
    source: { environmentId: threadRef.environmentId },
    records,
  });
  if (fragment === null) return false;
  clipboardData.setData(
    "text/plain",
    citations
      .map(({ summary, canvasTitle, canvasSlug }) => `${summary} - ${canvasTitle} (${canvasSlug})`)
      .join("\n"),
  );
  clipboardData.setData(
    COMPOSER_TEXT_CLIPBOARD_MIME,
    records.map((record) => formatComposerContextReference(record)).join(" "),
  );
  clipboardData.setData(COMPOSER_CONTEXT_CLIPBOARD_MIME, fragment);
  return true;
}

/**
 * The editor also takes keys pressed while nothing has focus. Here those are the chat's, so a
 * Backspace after clicking the timeline must not delete the selected frame. The editor skips
 * keys while an ancestor is inert, and its listener runs after this one.
 */
function useLeaveUnfocusedKeysToChat(
  rootRef: { readonly current: HTMLElement | null },
  active: boolean,
) {
  // oxlint-disable-next-line t3code/no-unreasoned-state-sync -- window key listener held while the panel is visible
  useEffect(() => {
    if (!active) return;
    const onKeyDown = (event: KeyboardEvent) => {
      const root = rootRef.current;
      if (!root || event.target !== root.ownerDocument.body || root.inert) return;
      root.inert = true;
      setTimeout(() => {
        root.inert = false;
      });
    };
    window.addEventListener("keydown", onKeyDown, true);
    return () => window.removeEventListener("keydown", onKeyDown, true);
  }, [rootRef, active]);
}

export default function OfficeCanvasPanel(props: {
  readonly threadRef: ScopedThreadRef;
  readonly canvasSlug: string | undefined;
  readonly focusNodeId: string | undefined;
  readonly composerDraftTarget: ScopedThreadRef | DraftId;
  readonly visible?: boolean;
}) {
  const { threadRef, canvasSlug, composerDraftTarget, visible = true } = props;
  const gt = useGT();
  const { resolvedTheme } = useTheme();
  const rootRef = useRef<HTMLDivElement>(null);
  useLeaveUnfocusedKeysToChat(rootRef, visible);

  const showCanvas = (slug: string | null) =>
    useRightPanelStore.getState().setOfficeCanvas(threadRef, slug);
  const cite = (citations: ReadonlyArray<CanvasCitation>) => {
    const { addReviewComment } = useComposerDraftStore.getState();
    for (const citation of citations) addReviewComment(composerDraftTarget, chipOf(citation));
  };

  const documentRef = useRef<DocumentDetail | null>(null);
  const selectedIdsRef = useRef<ReadonlyArray<string>>([]);
  const copySelectedNodes = (event: ClipboardEvent<HTMLElement>) => {
    const target = event.target as Element;
    const canvas = documentRef.current;
    if (!canvas?.canvasData || !target.closest("[data-canvas-editor]")) return;
    // Text selected in the inspector or a field copies as text.
    if (isEditableFocused(target)) return;
    const selection = target.ownerDocument.getSelection();
    if (selection && !selection.isCollapsed && event.currentTarget.contains(selection.anchorNode))
      return;
    const citations = buildNodeCitations(canvas.canvasData, canvas, selectedIdsRef.current);
    if (!writeCitationsToClipboard(event.clipboardData, citations, threadRef)) return;
    event.preventDefault();
    toastManager.add({
      type: "success",
      title: gt`Copied from the canvas`,
      description: gt`Paste into a message to reference it.`,
    });
  };

  return (
    <div
      ref={rootRef}
      {...{ [OFFICE_CANVAS_PANEL_ATTRIBUTE]: "" }}
      className="min-h-0 flex-1 overflow-hidden"
      onCopy={copySelectedNodes}
    >
      <RenderErrorBoundary
        resetKeys={[canvasSlug]}
        fallback={
          <div className="flex h-full flex-col items-center justify-center gap-3 p-4 text-sm text-muted-foreground">
            <T>Could not show this canvas.</T>
            <Button size="sm" variant="outline" onClick={() => showCanvas(null)}>
              <T>Show all canvases</T>
            </Button>
          </div>
        }
      >
        <OfficeCanvasProvider client={officeClient} theme={resolvedTheme}>
          {canvasSlug === undefined ? (
            <OfficeCanvasPicker onOpen={showCanvas} />
          ) : (
            <OfficeCanvas
              slug={canvasSlug}
              focusNodeId={props.focusNodeId ?? null}
              chrome={{ topBar: "compact" }}
              citeLabel={gt`Cite in chat`}
              onCite={cite}
              onRegisterFlush={registerOfficeCanvasFlush}
              onBack={() => showCanvas(null)}
              onDeleted={() => showCanvas(null)}
              onSlugChanged={showCanvas}
              onDocumentChange={(document) => {
                documentRef.current = document;
              }}
              onSelectionChange={(nodeIds) => {
                selectedIdsRef.current = nodeIds;
              }}
            />
          )}
        </OfficeCanvasProvider>
      </RenderErrorBoundary>
    </div>
  );
}
