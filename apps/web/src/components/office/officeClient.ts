import { createCanvasClient } from "@office/canvas-react";

/** One client for the whole app, so panels and previews share its cache and event stream. */
export const officeClient = createCanvasClient({ actor: "t3" });
