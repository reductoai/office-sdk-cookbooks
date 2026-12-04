import { Suspense } from "react";
import { ConfirmHost } from "./confirm.tsx";
import { Editor } from "./Editor.tsx";
import { Home } from "./Home.tsx";
import { useRoute } from "./route.ts";

export function App() {
  const route = useRoute();
  return (
    <>
      <Suspense fallback={<div className="loading" aria-busy="true" />}>
        {route.page === "file" ? <Editor key={route.id} id={route.id} /> : <Home />}
      </Suspense>
      <ConfirmHost />
    </>
  );
}
