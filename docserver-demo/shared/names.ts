const ADJECTIVES = [
  "Amber",
  "Brisk",
  "Calm",
  "Dusky",
  "Eager",
  "Frosty",
  "Gentle",
  "Hazel",
  "Ivory",
  "Jolly",
  "Keen",
  "Lucky",
  "Mellow",
  "Nimble",
  "Olive",
  "Plucky",
  "Quiet",
  "Rusty",
  "Sunny",
  "Tidy",
  "Velvet",
  "Witty",
];
const ANIMALS = [
  "Badger",
  "Crane",
  "Dingo",
  "Egret",
  "Ferret",
  "Gecko",
  "Heron",
  "Ibis",
  "Jackal",
  "Koala",
  "Lemur",
  "Marten",
  "Newt",
  "Otter",
  "Puffin",
  "Quokka",
  "Raven",
  "Stoat",
  "Tapir",
  "Vole",
  "Walrus",
  "Yak",
];

export const PERSON_NAME_MAX = 40;

/** The name a person has until they pick one: fixed by their id, so every tab agrees. */
export function defaultName(id: string): string {
  let hash = 0;
  for (let i = 0; i < id.length; i++) hash = (Math.imul(hash, 31) + id.charCodeAt(i)) >>> 0;
  return `${ADJECTIVES[hash % ADJECTIVES.length]} ${ANIMALS[Math.floor(hash / ADJECTIVES.length) % ANIMALS.length]}`;
}

/** A name someone typed, tidied; null when it is empty, too long or holds control characters. */
export function personName(value: unknown): string | null {
  if (typeof value !== "string") return null;
  const name = value.replace(/\s+/g, " ").trim();
  if (!name || name.length > PERSON_NAME_MAX || /[\u0000-\u001f\u007f]/.test(name)) return null;
  return name;
}
