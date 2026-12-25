import { CanvasFramePreview, OfficeCanvasProvider } from "@office/canvas-react";

import { useTheme } from "~/hooks/useTheme";
import { officeClient } from "./officeClient";

export default function OfficeCanvasPreview(props: {
  readonly canvasSlug: string;
  readonly nodeId: string | null;
}) {
  const { resolvedTheme } = useTheme();
  return (
    <OfficeCanvasProvider client={officeClient} theme={resolvedTheme} className="h-auto">
      <CanvasFramePreview slug={props.canvasSlug} nodeId={props.nodeId} />
    </OfficeCanvasProvider>
  );
}
