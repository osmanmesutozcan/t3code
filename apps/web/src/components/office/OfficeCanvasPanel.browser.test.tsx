import "~/index.css";

import { applyCanvasPatchOps } from "@office/canvas-core/canvasPatch";
import type { CanvasDocument, CanvasPatchOp } from "@office/canvas-core/types";
import { createMemoryHistory } from "@tanstack/react-router";
import { scopeThreadRef } from "@t3tools/client-runtime/environment";
import { DEFAULT_CLIENT_SETTINGS } from "@t3tools/contracts/settings";
import type * as Context from "effect/Context";
import { expect, it, vi } from "vite-plus/test";
import { page, userEvent } from "vite-plus/test/browser";

import { AppRoot } from "~/AppRoot";
// The route loads these lazily; importing them here keeps their first transform out of the timeout.
import "~/components/ChatView";
import "./OfficeCanvasPanel";
import { useComposerDraftStore } from "~/composerDraftStore";
import { __setClientSettingsForTests } from "~/hooks/useSettings";
import { selectActiveRightPanelSurface, useRightPanelStore } from "~/rightPanelStore";
import { getRouter } from "~/router";
import {
  dispatchedCommands,
  ENVIRONMENT_ID,
  installFakeEnvironment,
  threadWithHistory,
  type FakeDriver,
} from "../../../test/fakeEnvironment";
import { render } from "../../../test/render";

// oxlint-disable-next-line t3code/no-mock-soup-in-tests -- the socket is the only fake layer of the app
vi.mock(
  "../../../../../packages/client-runtime/src/connection/driver.ts",
  async (importOriginal) => {
    const [actual, { fakeDriver }, Layer] = await Promise.all([
      importOriginal<{ readonly ConnectionDriver: Context.Key<unknown, FakeDriver> }>(),
      import("../../../test/fakeEnvironment"),
      import("effect/Layer"),
    ]);
    return { ...actual, layer: Layer.succeed(actual.ConnectionDriver, fakeDriver) };
  },
);

// The panel gets a client with its own network, so no test can reach the Office on this machine.
const network = vi.hoisted(() => ({
  fetch: null as ((path: string, init?: RequestInit) => Promise<Response>) | null,
  online: false,
}));
// oxlint-disable-next-line t3code/no-mock-soup-in-tests -- the panel owns its client; this keeps tests off the real server
vi.mock(import("@office/canvas-react"), async (original) => {
  const actual = await original();
  class FakeEventSource {
    onopen: (() => void) | null = null;
    onerror: (() => void) | null = null;
    onmessage: (() => void) | null = null;
    constructor() {
      queueMicrotask(() => (network.online ? this.onopen?.() : this.onerror?.()));
    }
    close() {}
  }
  return {
    ...actual,
    createCanvasClient: () =>
      actual.createCanvasClient({
        baseUrl: "http://office.invalid",
        fetch: async (input, init) => {
          if (!network.fetch) throw new TypeError("Failed to fetch");
          return network.fetch(new URL(String(input)).pathname, init);
        },
        EventSource: FakeEventSource as unknown as typeof EventSource,
      }),
  };
});

function installFakeOffice(options: { readonly online: boolean }) {
  const canvasData: CanvasDocument = {
    version: 1,
    themes: {},
    variables: {},
    comments: [],
    pages: [
      {
        id: "page-1",
        name: "Screens",
        connectors: [],
        nodes: [
          {
            id: "hero",
            type: "frame",
            name: "Hero",
            x: 0,
            y: 0,
            width: 320,
            height: 200,
            layout: "free",
            children: [],
          },
          {
            id: "footer",
            type: "frame",
            name: "Footer",
            x: 0,
            y: 260,
            width: 320,
            height: 80,
            layout: "free",
            children: [],
          },
        ] as CanvasDocument["pages"][number]["nodes"],
      },
      {
        id: "page-2",
        name: "Settings",
        connectors: [],
        nodes: [
          {
            id: "settings-card",
            type: "frame",
            name: "Settings Card",
            x: 0,
            y: 0,
            width: 320,
            height: 200,
            layout: "free",
            children: [],
          },
        ] as CanvasDocument["pages"][number]["nodes"],
      },
    ],
  } as unknown as CanvasDocument;
  let document = {
    id: 1,
    kind: "canvas",
    slug: "checkout",
    title: "Checkout flow",
    icon: "Layers",
    color: "violet",
    projectId: null,
    projectSlug: null,
    projectName: null,
    projectPrefix: null,
    linkedItemKeys: [],
    linkedItems: [],
    tags: [],
    pinned: false,
    excerpt: "",
    wordCount: 0,
    author: "t3",
    lastEditedBy: "t3",
    createdAt: "2026-01-01T00:00:00.000Z",
    updatedAt: "2026-01-01T00:00:00.000Z",
    body: "",
    canvasData,
  };
  const patches: CanvasPatchOp[][] = [];
  let gate = Promise.resolve();

  network.online = options.online;
  network.fetch = async (pathname, init) => {
    if (!options.online) throw new TypeError("Failed to fetch");
    if (init?.method === "PATCH") {
      const { ops } = JSON.parse(String(init.body)) as { ops: CanvasPatchOp[] };
      patches.push(ops);
      await gate;
      document = {
        ...document,
        updatedAt: `2026-01-01T00:00:0${patches.length}.000Z`,
        canvasData: applyCanvasPatchOps(document.canvasData, ops).next,
      };
      return Response.json({ document, rebased: false });
    }
    if (pathname === "/api/documents") return Response.json([document]);
    if (pathname === "/api/documents/checkout") return Response.json(document);
    return Response.json({ ok: true });
  };

  return {
    patches,
    holdSaves() {
      const held = Promise.withResolvers<void>();
      gate = held.promise;
      return held.resolve;
    },
    [Symbol.dispose]() {
      network.fetch = null;
    },
  };
}

async function openOfficePanel(threadId: string) {
  // Wide enough that the floating sidebar leaves the composer clear.
  await page.viewport(2200, 1000);
  await using stack = new AsyncDisposableStack();
  const thread = threadWithHistory(threadId, 1);
  stack.use(installFakeEnvironment([thread], { acceptCommands: true }));
  __setClientSettingsForTests({
    ...DEFAULT_CLIENT_SETTINGS,
    onboardingCompletedAt: "2026-01-01T00:00:00.000Z",
  });
  const router = getRouter(
    createMemoryHistory({ initialEntries: [`/${ENVIRONMENT_ID}/${thread.id}`] }),
  );
  await router.load();
  stack.use(await render(<AppRoot router={router} />, { router: false }));
  await expect.element(page.getByText(`Answer 0 for ${threadId}.`)).toBeVisible();
  const ref = scopeThreadRef(ENVIRONMENT_ID, thread.id);
  useRightPanelStore.getState().open(ref, "office");
  return { app: stack.move(), ref };
}

const sentMessages = () =>
  dispatchedCommands().filter((command) => command.type === "message.dispatch");

it("cites a frame in the composer and saves canvas edits before the message goes out", async () => {
  using office = installFakeOffice({ online: true });
  const { app, ref } = await openOfficePanel("thread-office-cite");
  await using _app = app;
  const draft = () => useComposerDraftStore.getState().getComposerDraft(ref);

  await userEvent.click(page.getByRole("button", { name: /Checkout flow/ }));
  expect(
    selectActiveRightPanelSurface(useRightPanelStore.getState().byThreadKey, ref),
  ).toMatchObject({ kind: "office", canvasSlug: "checkout" });

  const stage = page.getByLabelText("Canvas page Screens");
  await expect.element(stage).toBeVisible();
  await vi.waitFor(() =>
    expect(document.querySelector('[data-node-id="hero"]')).toBeInstanceOf(HTMLElement),
  );
  // Looked up again each time: opening the canvas anew replaces its elements.
  const hero = () =>
    document.querySelector<HTMLElement>('[data-canvas-editor] [data-node-id="hero"]')!;
  await userEvent.click(hero());

  // Letters pick canvas tools instead of landing in the composer.
  await userEvent.keyboard("v");
  expect(draft()?.prompt ?? "").toBe("");

  await userEvent.click(page.getByRole("button", { name: "Cite in chat" }));
  await userEvent.fill(page.getByLabelText("Comment on Hero"), "Make it calmer");
  await userEvent.keyboard("{Enter}");
  await vi.waitFor(() =>
    expect(draft()?.reviewComments).toEqual([
      expect.objectContaining({
        rangeLabel: "Hero",
        text: "Make it calmer",
        diff: expect.stringContaining('canvas="checkout"'),
      }),
    ]),
  );
  expect(draft()?.reviewComments[0]?.diff).not.toContain("Make it calmer");
  await expect
    .element(page.getByTestId("composer-editor").getByText("Hero", { exact: true }))
    .toBeVisible();

  // The chip shows the frame and the note, not the agent's markup, and leads back to the canvas.
  await userEvent.click(page.getByRole("button", { name: /Office canvas, Hero/ }));
  const card = page.getByRole("dialog");
  await expect.element(card.getByText("Make it calmer")).toBeVisible();
  await expect.element(card.getByText("Checkout flow › Screens")).toBeVisible();
  await expect.element(card.getByRole("img", { name: "Checkout flow, Hero" })).toBeVisible();
  await expect.element(card.getByText("selected_canvas_node")).not.toBeInTheDocument();
  useRightPanelStore.getState().setOfficeCanvas(ref, null);
  await userEvent.click(card.getByRole("button", { name: "Open canvas" }));
  await expect.element(card).not.toBeInTheDocument();
  await expect.element(stage).toBeVisible();
  await vi.waitFor(() =>
    expect(
      selectActiveRightPanelSurface(useRightPanelStore.getState().byThreadKey, ref),
    ).toMatchObject({ canvasSlug: "checkout", focusNodeId: "hero" }),
  );

  // Keys pressed while nothing has focus are the chat's: the selected frame stays.
  (document.activeElement as HTMLElement | null)?.blur();
  await userEvent.keyboard("{Backspace}");

  const releaseSave = office.holdSaves();
  await userEvent.click(hero());
  await userEvent.keyboard("{ArrowRight}");
  await userEvent.click(page.getByTestId("composer-editor"));
  await userEvent.keyboard("Look at this{Enter}{Enter}");
  await vi.waitFor(() => expect(office.patches).toHaveLength(1));
  // Only the nudge: the Backspace above deleted nothing.
  expect(office.patches[0]).toEqual([expect.objectContaining({ op: "move_node", nodeId: "hero" })]);
  // What the second Enter gets while the first one waits for the save.
  await expect.element(page.getByText("Still sending your previous message.")).toBeVisible();
  expect(sentMessages()).toEqual([]);
  releaseSave();
  await vi.waitFor(() => expect(sentMessages()).toHaveLength(1));
  expect(JSON.stringify(sentMessages()[0])).toContain("Make it calmer");
  await vi.waitFor(() => expect(draft()?.reviewComments ?? []).toEqual([]));

  // The canvas duplicates the frame, and the chat does not open its diff for the same keys.
  await userEvent.click(hero());
  await userEvent.keyboard("{ControlOrMeta>}d{/ControlOrMeta}");
  await vi.waitFor(() => expect(office.patches).toHaveLength(2));
  expect(selectActiveRightPanelSurface(useRightPanelStore.getState().byThreadKey, ref)?.kind).toBe(
    "office",
  );
  expect(sentMessages()).toHaveLength(1);
});

it("copies selected frames as chips for the composer and as text for other apps", async () => {
  using _office = installFakeOffice({ online: true });
  const { app, ref } = await openOfficePanel("thread-office-copy");
  await using _app = app;
  const copiedText: Array<string | undefined> = [];
  const recordCopy = (event: ClipboardEvent) =>
    copiedText.push(event.clipboardData?.getData("text/plain"));
  const citedLabels = () =>
    useComposerDraftStore
      .getState()
      .getComposerDraft(ref)
      ?.reviewComments.map(({ rangeLabel }) => rangeLabel);

  await userEvent.click(page.getByRole("button", { name: /Checkout flow/ }));
  const node = (id: string) =>
    document.querySelector<HTMLElement>(`[data-canvas-editor] [data-node-id="${id}"]`)!;
  await vi.waitFor(() => expect(node("footer")).toBeInstanceOf(HTMLElement));
  await userEvent.click(node("hero"));
  await userEvent.keyboard("{Shift>}");
  await userEvent.click(node("footer"));
  await userEvent.keyboard("{/Shift}");
  window.addEventListener("copy", recordCopy);
  await userEvent.copy();
  window.removeEventListener("copy", recordCopy);
  expect(copiedText).toHaveLength(1);
  const lines = copiedText[0]!.split("\n");
  expect(lines).toHaveLength(2);
  expect(lines[0]).toMatch(/^\[frame #hero\] Hero.* - Checkout flow \(checkout\)$/);
  expect(lines[1]).toMatch(/^\[frame #footer\] Footer.* - Checkout flow \(checkout\)$/);
  await expect.element(page.getByText("Copied from the canvas")).toBeVisible();

  await userEvent.click(page.getByTestId("composer-editor"));
  await userEvent.paste();
  await expect.element(page.getByRole("button", { name: /Office canvas, Hero/ })).toBeVisible();
  await expect.element(page.getByRole("button", { name: /Office canvas, Footer/ })).toBeVisible();
  expect(citedLabels()).toEqual(["Hero", "Footer"]);
  expect(useComposerDraftStore.getState().getComposerDraft(ref)?.reviewComments[0]?.diff).toContain(
    'node_id="hero"',
  );

  await userEvent.paste();
  // A second paste adds chips, but the agent still gets each frame once.
  await expect.element(page.getByRole("button", { name: /Office canvas, Hero/ })).toHaveLength(2);
  expect(citedLabels()).toEqual(["Hero", "Footer"]);
});

it("says that Office is not running, and still sends messages", async () => {
  using _office = installFakeOffice({ online: false });
  const { app } = await openOfficePanel("thread-office-offline");
  await using _app = app;

  await expect.element(page.getByText("Office server isn't running")).toBeVisible();
  await userEvent.click(page.getByTestId("composer-editor"));
  await userEvent.keyboard("Hello{Enter}");
  await vi.waitFor(() => expect(sentMessages()).toHaveLength(1));
});

it("keeps full-screen preference and Office canvas page and scroll position across right panel toggle", async () => {
  using _office = installFakeOffice({ online: true });
  const { app } = await openOfficePanel("thread-office-preserve-state");
  await using _app = app;

  await userEvent.click(page.getByRole("button", { name: /Checkout flow/ }));
  await expect.element(page.getByLabelText("Canvas page Screens")).toBeVisible();

  // Switch to the second page ("Settings") before maximizing so the floating sidebar does not cover the bottom-left page switcher.
  await userEvent.click(page.getByRole("button", { name: "Page: Screens" }));
  await userEvent.click(
    page
      .getByRole("dialog", { name: "Pages" })
      .getByRole("button", { name: "Settings", exact: true }),
  );
  const settingsStage = page.getByLabelText("Canvas page Settings");
  await expect.element(settingsStage).toBeVisible();
  await vi.waitFor(() =>
    expect(document.querySelector('[data-node-id="settings-card"]')).toBeInstanceOf(HTMLElement),
  );

  // Maximize the right panel.
  await userEvent.click(page.getByRole("button", { name: /Expand panel|Maximize/i }));
  await vi.waitFor(() =>
    expect(document.querySelector('[data-preview-panel-maximized="true"]')).toBeInstanceOf(
      HTMLElement,
    ),
  );

  // Pan the canvas via wheel and record the camera transform.
  const stageEl = document.querySelector<HTMLElement>('[aria-label="Canvas page Settings"]')!;
  const worldEl = () => stageEl.querySelector<HTMLElement>('[style*="transform-origin"]')!;
  const initialTransform = worldEl().style.transform;
  stageEl.dispatchEvent(
    new WheelEvent("wheel", { bubbles: true, cancelable: true, deltaX: 120, deltaY: 85 }),
  );
  await vi.waitFor(() => expect(worldEl().style.transform).not.toBe(initialTransform));
  const pannedTransform = worldEl().style.transform;

  // Toggle the right panel off and back on.
  const toggleButton = () =>
    document.querySelector<HTMLButtonElement>("[data-right-panel-toggle]")!;
  await userEvent.click(toggleButton());
  await vi.waitFor(() => expect(document.querySelector("[data-preview-panel-mode]")).toBeNull());

  await userEvent.click(toggleButton());
  await vi.waitFor(() =>
    expect(document.querySelector('[data-preview-panel-maximized="true"]')).toBeInstanceOf(
      HTMLElement,
    ),
  );
  await expect.element(settingsStage).toBeVisible();
  expect(worldEl().style.transform).toBe(pannedTransform);
});
