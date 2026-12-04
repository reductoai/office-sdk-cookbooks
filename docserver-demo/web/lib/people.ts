const PEER_COLORS = ["#d97706", "#c0392b", "#1e8a4c", "#2563eb", "#9333ea", "#0891b2", "#db2777"];

/** A person's colour, the same in every tab and on the home page. */
export function peerColor(id: string): string {
  let hash = 0;
  for (const ch of id) hash = (hash * 31 + ch.charCodeAt(0)) >>> 0;
  return PEER_COLORS[hash % PEER_COLORS.length]!;
}

/** One or two letters for an avatar: "Ada Lovelace" → "AL". */
export function initials(name: string): string {
  const parts = name.split(/[\s._+-]+/).filter(Boolean);
  return (
    parts
      .slice(0, 2)
      .map((part) => part[0]!.toUpperCase())
      .join("") || "?"
  );
}
