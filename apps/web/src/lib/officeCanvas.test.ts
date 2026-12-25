import { afterEach, describe, expect, it, vi } from "vite-plus/test";

import { reviewCommentContextLabel, reviewCommentContextRecord } from "./composerContextRecords";
import { officeCanvasReviewComment } from "./officeCanvasContext";
import { flushOfficeCanvases, registerOfficeCanvasFlush } from "./officeCanvasFlush";

const citation = {
  canvasSlug: "checkout",
  canvasTitle: "Checkout / v2",
  pageId: "page-1",
  nodeId: "hero",
  label: "Hero 12",
  comment: "Make it calmer",
};

describe("officeCanvasReviewComment", () => {
  it("carries the note and the agent text, and shows the node's name", () => {
    const comment = officeCanvasReviewComment(citation, "<selected_canvas_node/>");
    expect(reviewCommentContextLabel(comment)).toBe("Hero 12");
    expect(reviewCommentContextRecord(comment)).toMatchObject({
      kind: "review-comment",
      label: "Hero 12",
      sectionTitle: "Office canvas",
      filePath: "Checkout / v2",
      text: "Make it calmer",
      diff: "<selected_canvas_node/>",
      fenceLanguage: "xml",
    });
  });

  it("keeps one chip per node and comment thread", () => {
    const id = (extra: object) => officeCanvasReviewComment({ ...citation, ...extra }, "").id;
    expect(id({ comment: "Other" })).toBe(id({}));
    expect(id({ nodeId: "footer" })).not.toBe(id({}));
    expect(id({ commentThreadId: "thread-1" })).not.toBe(id({}));
    expect(id({ canvasSlug: "cart" })).not.toBe(id({}));
  });
});

describe("flushOfficeCanvases", () => {
  afterEach(() => vi.useRealTimers());

  it("is null with no canvas open, and waits for every open one", async () => {
    expect(flushOfficeCanvases()).toBeNull();
    const first = Promise.withResolvers<void>();
    const closeFirst = registerOfficeCanvasFlush(() => first.promise);
    const closeSecond = registerOfficeCanvasFlush(() => Promise.reject(new Error("offline")));
    const settled = vi.fn();
    const flush = flushOfficeCanvases()!.then(settled);
    await Promise.resolve();
    expect(settled).not.toHaveBeenCalled();
    first.resolve();
    await flush;
    closeFirst();
    closeSecond();
    await flushOfficeCanvases();
    expect(flushOfficeCanvases()).toBeNull();
  });

  it("waits for the last save of a canvas that just closed", async () => {
    const save = Promise.withResolvers<void>();
    registerOfficeCanvasFlush(() => save.promise)();
    const flush = flushOfficeCanvases();
    expect(flush).not.toBeNull();
    save.resolve();
    await flush;
    expect(flushOfficeCanvases()).toBeNull();
  });

  it("gives up on a canvas that never answers", async () => {
    vi.useFakeTimers();
    const close = registerOfficeCanvasFlush(() => new Promise(() => {}));
    const settled = vi.fn();
    void flushOfficeCanvases()!.then(settled);
    await vi.advanceTimersByTimeAsync(2_999);
    expect(settled).not.toHaveBeenCalled();
    await vi.advanceTimersByTimeAsync(1);
    expect(settled).toHaveBeenCalledOnce();
    close();
  });
});
