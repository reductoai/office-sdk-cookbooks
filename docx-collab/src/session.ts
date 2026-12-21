import { createClient } from "@liveblocks/client";
import { getYjsProviderForRoom } from "@liveblocks/yjs";
import { applyUpdate } from "yjs";

export type SessionInfo = {
  publicApiKey: string;
  roomId: string;
  original: string;
  seed: string;
  block: number;
};

const decode = (value: string) => Uint8Array.from(atob(value), (c) => c.charCodeAt(0));

export async function join() {
  const response = await fetch("/session", { method: "POST" });
  if (!response.ok) throw new Error("Could not start a document session.");
  const { publicApiKey, roomId, original, seed, block }: SessionInfo = await response.json();
  const name = ["Alice", "Bob", "Casey", "Drew"][block - 1] ?? `Guest ${block}`;
  const client = createClient({ publicApiKey, preventUnsavedChanges: true });
  const { room, leave } = client.enterRoom(roomId);
  const provider = getYjsProviderForRoom(room);
  applyUpdate(provider.getYDoc(), decode(seed));

  return {
    room,
    leave,
    provider,
    original: { name: "Shared notes.docx", bytes: decode(original) },
    writer: { name, block },
  };
}
