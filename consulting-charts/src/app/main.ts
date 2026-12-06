import "@fontsource-variable/geist";
import "@ui-sdk/core/web.css";
import "./styles.css";
import { mount } from "svelte";
import App from "./App.svelte";
import { ensureLicenseSession } from "./license-session.ts";

void ensureLicenseSession().then(() => {
  mount(App, { target: document.getElementById("root")! });
});
