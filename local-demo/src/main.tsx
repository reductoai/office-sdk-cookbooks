import "@fontsource-variable/geist";
import "./styles.css";
import "./theme.ts";
import { createRoot } from "react-dom/client";
import { App } from "./App.tsx";
import { ensureLicenseSession } from "./license-session.ts";

void ensureLicenseSession().then(() => {
  createRoot(document.getElementById("root")!).render(<App />);
});
