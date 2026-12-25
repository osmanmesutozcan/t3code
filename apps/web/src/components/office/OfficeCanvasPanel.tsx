import {
  CanvasOfflineState,
  createCanvasClient,
  DocumentIconTile,
  formatCanvasCitationsForAgent,
  OfficeCanvas,
  OfficeCanvasProvider,
  useCanvasConnection,
  useOfficeCanvases,
  type CanvasCitation,
} from "@office/canvas-react";
import type { ScopedThreadRef } from "@t3tools/contracts";
import { T, useGT } from "gt-react";
import { PinIcon } from "lucide-react";
import { useEffect, useRef, useState } from "react";

import { RelativeTime } from "~/components/RelativeTime";
import { RenderErrorBoundary } from "~/components/RenderErrorBoundary";
import { Button } from "~/components/ui/button";
import { Input } from "~/components/ui/input";
import { Spinner } from "~/components/ui/spinner";
import { type DraftId, useComposerDraftStore } from "~/composerDraftStore";
import { useTheme } from "~/hooks/useTheme";
import { officeCanvasReviewComment } from "~/lib/officeCanvasContext";
import { registerOfficeCanvasFlush } from "~/lib/officeCanvasFlush";
import { OFFICE_CANVAS_PANEL_ATTRIBUTE } from "~/lib/officeCanvasKeys";
import { useRightPanelStore } from "~/rightPanelStore";

// One client for every thread's panel, so they share its cache and event stream.
const officeClient = createCanvasClient({ actor: "t3" });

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

/**
 * The editor also takes keys pressed while nothing has focus. Here those are the chat's, so a
 * Backspace after clicking the timeline must not delete the selected frame. The editor skips
 * keys while an ancestor is inert, and its listener runs after this one.
 */
function useLeaveUnfocusedKeysToChat(rootRef: { readonly current: HTMLElement | null }) {
  // oxlint-disable-next-line t3code/no-unreasoned-state-sync -- window key listener held while the panel is mounted
  useEffect(() => {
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
  }, [rootRef]);
}

export default function OfficeCanvasPanel(props: {
  readonly threadRef: ScopedThreadRef;
  readonly canvasSlug: string | undefined;
  readonly composerDraftTarget: ScopedThreadRef | DraftId;
}) {
  const { threadRef, canvasSlug, composerDraftTarget } = props;
  const gt = useGT();
  const { resolvedTheme } = useTheme();
  const rootRef = useRef<HTMLDivElement>(null);
  useLeaveUnfocusedKeysToChat(rootRef);

  const showCanvas = (slug: string | null) =>
    useRightPanelStore.getState().setOfficeCanvas(threadRef, slug);
  const cite = (citations: ReadonlyArray<CanvasCitation>) => {
    const { addReviewComment } = useComposerDraftStore.getState();
    for (const citation of citations) {
      // The chip carries the comment, so the agent must not read it a second time.
      const { comment: _comment, ...node } = citation;
      addReviewComment(
        composerDraftTarget,
        officeCanvasReviewComment(citation, formatCanvasCitationsForAgent([node])),
      );
    }
  };

  return (
    <div
      ref={rootRef}
      {...{ [OFFICE_CANVAS_PANEL_ATTRIBUTE]: "" }}
      className="min-h-0 flex-1 overflow-hidden"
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
              chrome={{ topBar: "compact" }}
              citeLabel={gt`Cite in chat`}
              onCite={cite}
              onRegisterFlush={registerOfficeCanvasFlush}
              onBack={() => showCanvas(null)}
              onDeleted={() => showCanvas(null)}
              onSlugChanged={showCanvas}
            />
          )}
        </OfficeCanvasProvider>
      </RenderErrorBoundary>
    </div>
  );
}
