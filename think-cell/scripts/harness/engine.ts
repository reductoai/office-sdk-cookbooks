// Lays out decks with the native engine.
import "./license.ts";
import { runPptxPipelineNode } from "@reductoai/pptx/node";

/** The laid-out pages of a deck, hidden slides included. */
export async function layoutPages(bytes: Uint8Array): Promise<unknown[]> {
  const doc = await runPptxPipelineNode(bytes, { includeHiddenSlides: true });
  return doc.pages;
}
