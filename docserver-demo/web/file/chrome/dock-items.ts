import { PanelBottom, PanelLeft, PanelRight, PanelTop } from "@lucide/svelte";

export const DOCK_ITEMS = [
  { value: "top", label: "Dock toolbar on top", icon: PanelTop },
  { value: "bottom", label: "Float toolbar at the bottom", icon: PanelBottom },
  { value: "left", label: "Dock toolbar on the left", icon: PanelLeft },
  { value: "right", label: "Dock toolbar on the right", icon: PanelRight },
] as const;

export const DOCK_KEYS = "alt+shift+d";
