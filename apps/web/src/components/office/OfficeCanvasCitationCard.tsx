import type { ScopedThreadRef } from "@t3tools/contracts";
import { T } from "gt-react";
import { lazy, Suspense } from "react";

import ChatMarkdown from "~/components/ChatMarkdown";
import { RenderErrorBoundary } from "~/components/RenderErrorBoundary";
import { Button } from "~/components/ui/button";
import { PopoverClose } from "~/components/ui/popover";
import { trackRequiredChunkLoad } from "~/lib/chunkReloadGuard";
import { citedOfficeCanvasNode, openOfficeCanvas } from "~/lib/officeCanvasContext";
import type { MarkdownExtensions } from "~/markdown/wordsHast";
import type { ReviewCommentContext } from "~/reviewCommentContext";

const OfficeCanvasPreview = lazy(() =>
  trackRequiredChunkLoad(() => import("./OfficeCanvasPreview")),
);
const USER_MARKDOWN: MarkdownExtensions = { userMessage: true, leadingWhitespace: true };

/** What a canvas chip opens: the user's note, and the frame as it looks now. Needs a popover around it. */
export function OfficeCanvasCitationCard(props: {
  readonly comment: Pick<
    ReviewCommentContext,
    "sectionId" | "filePath" | "rangeLabel" | "text" | "diff"
  >;
  /** Where the canvas opens. Null for a guest, who cannot reach this Office either. */
  readonly threadRef: ScopedThreadRef | null;
}) {
  const { comment, threadRef } = props;
  const { canvasSlug, nodeId, heading } = citedOfficeCanvasNode(comment);
  const note = comment.text.trim();
  return (
    <div className="flex flex-col gap-2.5">
      <div className="flex items-start gap-3">
        <div className="min-w-0 flex-1">
          <div dir="auto" className="truncate text-sm font-medium text-foreground">
            {comment.rangeLabel}
          </div>
          <div dir="auto" className="wrap-break-word text-xs text-muted-foreground">
            {[comment.filePath, ...(heading ? [heading] : [])].join(" › ")}
          </div>
        </div>
        {threadRef ? (
          <PopoverClose
            render={<Button size="xs" variant="outline" />}
            onClick={() => openOfficeCanvas(threadRef, canvasSlug, nodeId)}
          >
            <T>Open canvas</T>
          </PopoverClose>
        ) : null}
      </div>
      {note ? (
        <div className="wrap-break-word text-sm">
          <ChatMarkdown
            text={note}
            cwd={undefined}
            parseRawHtml={false}
            lineBreaks
            extensions={USER_MARKDOWN}
          />
        </div>
      ) : null}
      {threadRef ? (
        <RenderErrorBoundary fallback={null}>
          <Suspense fallback={<div className="h-30 animate-pulse rounded-lg bg-muted" />}>
            <OfficeCanvasPreview canvasSlug={canvasSlug} nodeId={nodeId} />
          </Suspense>
        </RenderErrorBoundary>
      ) : null}
    </div>
  );
}
