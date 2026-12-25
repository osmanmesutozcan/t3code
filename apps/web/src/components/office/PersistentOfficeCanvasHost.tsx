import type { ScopedThreadRef } from "@t3tools/contracts";
import { lazy, Suspense, useLayoutEffect, useRef, useState } from "react";
import { createPortal } from "react-dom";

import type { DraftId } from "../../composerDraftStore";
import { trackRequiredChunkLoad } from "../../lib/chunkReloadGuard";
import { useOwnerWindow } from "../../lib/ownerWindow";
import type { RightPanelSurface } from "../../rightPanelStore";
import { loadOfficeCanvasPanel } from "../chat/rightPanelSurfacePreload";

const OfficeCanvasPanel = lazy(() => trackRequiredChunkLoad(loadOfficeCanvasPanel));

type OfficeSurface = Extract<RightPanelSurface, { kind: "office" }>;

/**
 * Keeps the thread's Office canvas mounted in one stable portal host while the tab exists,
 * moving the DOM node between the active panel slot and a hidden inert container so closing
 * and reopening the right panel (or switching tabs) preserves the open page and viewport.
 */
export function PersistentOfficeCanvasHost(props: {
  readonly threadRef: ScopedThreadRef;
  readonly surface: OfficeSurface;
  readonly composerDraftTarget: ScopedThreadRef | DraftId;
  readonly slot: HTMLDivElement | null;
  readonly visible: boolean;
}) {
  const { threadRef, surface, composerDraftTarget, slot, visible } = props;
  const view = useOwnerWindow();
  const hiddenHostRef = useRef<HTMLDivElement | null>(null);
  const [hostNode] = useState(() => {
    const node = view.document.createElement("div");
    node.className = "flex min-h-0 flex-1 flex-col overflow-hidden";
    return node;
  });

  // oxlint-disable-next-line t3code/no-unreasoned-state-sync -- moves the persistent portal host DOM node between the active panel slot and the hidden container
  useLayoutEffect(() => {
    const target = slot ?? hiddenHostRef.current;
    if (target && hostNode.parentNode !== target) {
      target.appendChild(hostNode);
    }
    hostNode.toggleAttribute("inert", !visible);
  }, [hostNode, slot, visible]);

  // oxlint-disable-next-line t3code/no-unreasoned-state-sync -- detaches the portal host DOM node when the Office tab unmounts
  useLayoutEffect(() => () => hostNode.remove(), [hostNode]);

  return (
    <>
      <div ref={hiddenHostRef} hidden inert aria-hidden="true" />
      {createPortal(
        <Suspense fallback={null}>
          <OfficeCanvasPanel
            threadRef={threadRef}
            canvasSlug={surface.canvasSlug}
            focusNodeId={surface.focusNodeId}
            composerDraftTarget={composerDraftTarget}
            visible={visible}
          />
        </Suspense>,
        hostNode,
      )}
    </>
  );
}
