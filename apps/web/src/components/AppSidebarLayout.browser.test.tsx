import { page, userEvent } from "vite-plus/test/browser";
import { describe, expect, it, vi } from "vite-plus/test";

import "~/index.css";

import { act, render, stubGlobal } from "../../test/render";
import { SidebarFooter, SidebarMenu, SidebarMenuButton, SidebarMenuItem } from "./ui/sidebar";
import { __setClientSettingsForTests } from "../hooks/useSettings";
import { COLLAPSED_SIDEBAR_TITLEBAR_INSET_CLASS } from "../workspaceTitlebar";

vi.mock(import("../state/server"), async (original) => {
  const actual = await original();
  const { Atom } = await import("effect/reactivity");
  const { compileResolvedKeybindingsConfig } = await import("@t3tools/shared/keybindings");
  const keybindings = compileResolvedKeybindingsConfig([
    { key: "mod+b", command: "sidebar.toggle", when: "!terminalFocus" },
  ]);
  return { ...actual, primaryServerKeybindingsAtom: Atom.make(keybindings) };
});
// The thread list needs live environments; the shortcut lives in the shell around it.
vi.mock(import("./Sidebar"), () => ({ default: (() => null) as never }));

import { AppSidebarLayout } from "./AppSidebarLayout";
import { SidebarPinButton } from "./sidebar/SidebarChrome";

describe("sidebar toggle shortcut", () => {
  it("leaves the key to a focused terminal when its rule excludes terminalFocus", async () => {
    await page.viewport(1280, 800);
    using _platform = vi.spyOn(navigator, "platform", "get").mockReturnValue("Linux x86_64");
    await using screen = await render(
      <AppSidebarLayout>
        <div className="ml-auto" data-terminal-owner="drawer">
          <textarea aria-label="Terminal input" />
        </div>
        <button type="button">Outside</button>
      </AppSidebarLayout>,
    );
    const wrapper = screen.container.querySelector('[data-slot="sidebar-wrapper"]')!;

    await userEvent.click(screen.getByRole("textbox", { name: "Terminal input" }));
    await userEvent.keyboard("{Control>}b{/Control}");
    expect(wrapper.getAttribute("data-sidebar-state")).toBe("expanded");

    await userEvent.click(screen.getByRole("button", { name: "Outside" }));
    await userEvent.keyboard("{Control>}b{/Control}");
    await vi.waitFor(() => expect(wrapper.getAttribute("data-sidebar-state")).toBe("collapsed"));
  });

  it("aligns the sidebar toggle icon with the sidebar icon column on Linux", async () => {
    await page.viewport(1280, 800);
    using _platform = vi.spyOn(navigator, "platform", "get").mockReturnValue("Linux x86_64");
    document.documentElement.classList.add("wco");
    const previousFontSize = document.documentElement.style.fontSize;
    try {
      await using screen = await render(
        <AppSidebarLayout>
          <div className="fixed bottom-0 left-0 w-64">
            <SidebarFooter>
              <SidebarMenu className="flex-row items-center">
                <SidebarMenuItem>
                  <SidebarMenuButton aria-label="Settings" size="icon">
                    <svg className="size-4" data-testid="footer-icon" />
                  </SidebarMenuButton>
                </SidebarMenuItem>
              </SidebarMenu>
            </SidebarFooter>
          </div>
        </AppSidebarLayout>,
      );

      const triggerIcon = screen.container.querySelector<SVGElement>(
        '[data-sidebar="trigger"] svg',
      )!;
      const footerIcon = screen.container.querySelector<SVGElement>('[data-testid="footer-icon"]')!;

      for (const fontSize of [16, 18]) {
        document.documentElement.style.fontSize = `${fontSize}px`;
        await vi.waitFor(() => {
          const triggerRect = triggerIcon.getBoundingClientRect();
          const footerRect = footerIcon.getBoundingClientRect();
          expect(triggerRect.left + triggerRect.width / 2).toBeCloseTo(
            footerRect.left + footerRect.width / 2,
            1,
          );
        });
      }

      document.documentElement.style.fontSize = "16px";
      await page.viewport(375, 800);
      await vi.waitFor(() => {
        const mobileTriggerRect = triggerIcon.getBoundingClientRect();
        const mobileFooterRect = footerIcon.getBoundingClientRect();
        expect(mobileTriggerRect.left + mobileTriggerRect.width / 2).toBeCloseTo(
          mobileFooterRect.left + mobileFooterRect.width / 2,
          1,
        );
      });
    } finally {
      document.documentElement.classList.remove("wco");
      document.documentElement.style.fontSize = previousFontSize;
    }
  });
});

// regression: #19079
it("disables macOS window dragging in native fullscreen and restores it on exit", async () => {
  using _platform = vi.spyOn(navigator, "platform", "get").mockReturnValue("MacIntel");
  let setFullscreen: (fullscreen: boolean) => void;
  using _bridge = stubGlobal("desktopBridge", {
    getWindowFullscreenState: () => true,
    onWindowFullscreenStateChange: (listener: (fullscreen: boolean) => void) => {
      setFullscreen = listener;
      return () => {};
    },
    onMenuAction: () => () => {},
  });
  await using screen = await render(
    <AppSidebarLayout>
      <header className="drag-region" />
    </AppSidebarLayout>,
  );
  const titlebar = screen.getByRole("banner").element();
  const region = () => getComputedStyle(titlebar).getPropertyValue("-webkit-app-region");
  expect(region()).not.toBe("drag");
  await act(() => setFullscreen(false));
  expect(region()).toBe("drag");
});

it("opens over the page without moving the content or its title bar", async () => {
  await page.viewport(1280, 800);
  // Earlier tests leave their saved open state behind.
  localStorage.removeItem("chat_thread_sidebar_open");
  using _platform = vi.spyOn(navigator, "platform", "get").mockReturnValue("Linux x86_64");
  await using screen = await render(
    <AppSidebarLayout>
      <main className="relative min-w-0 flex-1" data-testid="content">
        <header className={COLLAPSED_SIDEBAR_TITLEBAR_INSET_CLASS}>
          <h1 data-testid="title">Thread</h1>
        </header>
      </main>
    </AppSidebarLayout>,
  );
  const find = (selector: string) => screen.container.querySelector<HTMLElement>(selector)!;
  const wrapper = find('[data-slot="sidebar-wrapper"]');
  const panel = find('[data-slot="sidebar-container"]');
  const measure = () =>
    ["content", "title"].map((id) => {
      const { left, width } = find(`[data-testid="${id}"]`).getBoundingClientRect();
      return { left, width };
    });

  expect(wrapper.dataset.sidebarState).toBe("expanded");
  const before = measure();
  expect(before[0]).toEqual({ left: 0, width: 1280 });
  const { width, height } = panel.getBoundingClientRect();
  expect(panel.contains(document.elementFromPoint(width / 2, height / 2))).toBe(true);

  const rail = find('[data-slot="sidebar-rail"]');
  const drag = (type: string, clientX: number) =>
    act(async () => {
      rail.dispatchEvent(
        new PointerEvent(type, {
          bubbles: true,
          button: 0,
          buttons: type === "pointerup" ? 0 : 1,
          clientX,
          clientY: 300,
          pointerId: 1,
          pointerType: "mouse",
        }),
      );
    });
  using _capture = vi.spyOn(rail, "setPointerCapture").mockImplementation(() => {});
  await drag("pointerdown", width);
  await drag("pointermove", width + 80);
  await vi.waitFor(() => expect(panel.getBoundingClientRect().width).toBeGreaterThan(width));
  expect(measure()).toEqual(before);
  await drag("pointerup", width + 80);
  expect(measure()).toEqual(before);

  await userEvent.click(screen.getByRole("button", { name: /Toggle main sidebar/ }));
  await vi.waitFor(() => expect(wrapper.dataset.sidebarState).toBe("collapsed"));
  expect(measure()).toEqual(before);
});

it("moves the page aside while pinned and floats over it again once unpinned", async () => {
  await page.viewport(1280, 800);
  using _platform = vi.spyOn(navigator, "platform", "get").mockReturnValue("Linux x86_64");
  localStorage.removeItem("chat_thread_sidebar_open");
  localStorage.removeItem("chat_thread_sidebar_pinned");
  await using screen = await render(
    <AppSidebarLayout>
      <main className="relative min-w-0 flex-1" data-testid="content">
        <header className={COLLAPSED_SIDEBAR_TITLEBAR_INSET_CLASS} data-testid="header">
          <div className="flex justify-end">
            <SidebarPinButton onBackdrop={false} />
          </div>
        </header>
      </main>
    </AppSidebarLayout>,
  );
  const find = (selector: string) => screen.container.querySelector<HTMLElement>(selector)!;
  const left = () => find('[data-testid="content"]').getBoundingClientRect().left;
  const inset = () => parseFloat(getComputedStyle(find('[data-testid="header"]')).paddingLeft);
  const sidebarWidth = find('[data-slot="sidebar-container"]').getBoundingClientRect().width;
  const floatingInset = inset();
  expect(left()).toBe(0);
  expect(floatingInset).toBeGreaterThan(0);

  await userEvent.click(screen.getByRole("button", { name: "Pin sidebar", exact: true }));
  await vi.waitFor(() => expect(left()).toBe(sidebarWidth));
  expect(inset()).toBe(0);
  expect(localStorage.getItem("chat_thread_sidebar_pinned")).toBe("true");

  await userEvent.click(screen.getByRole("button", { name: /Toggle main sidebar/ }));
  await vi.waitFor(() => expect(left()).toBe(0));
  expect(inset()).toBe(floatingInset);
  await userEvent.click(screen.getByRole("button", { name: /Toggle main sidebar/ }));
  await vi.waitFor(() => expect(left()).toBe(sidebarWidth));

  await userEvent.click(screen.getByRole("button", { name: "Unpin sidebar", exact: true }));
  await vi.waitFor(() => expect(left()).toBe(0));
  expect(inset()).toBe(floatingInset);
});
