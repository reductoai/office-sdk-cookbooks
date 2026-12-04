import { mount, unmount } from "svelte";
import FilePage from "./file/FilePage.svelte";
import Home from "./home/Home.svelte";
import { fileIdFromLocation } from "./lib/format.ts";
import type { FileView } from "../shared/protocol.ts";
import "@fontsource-variable/geist";
import "./styles/app.css";
import "./lib/theme.svelte.ts";

const target = document.getElementById("app");
if (!target) throw new Error("missing #app");
// A new or uploaded file opens in place: no page load between the click and the editor.
let path = location.pathname;
function openFile(file: FileView, search = ""): void {
  history.pushState(null, "", `/d/${file.id}${search}`);
  path = location.pathname;
  void unmount(view);
  view = mount(FilePage, { target: target!, props: { opened: file } });
}
let view = fileIdFromLocation(location)
  ? mount(FilePage, { target })
  : mount(Home, { target, props: { openFile } });
addEventListener("popstate", () => {
  if (location.pathname !== path) location.reload();
});
