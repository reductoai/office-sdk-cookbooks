import { useRef } from "react";
import { type FileKind, stemOf, withExtension } from "./kinds.ts";

/** An inline rename box: Enter or leaving it keeps the name, Escape drops the change. */
export function NameField({
  name,
  kind,
  className,
  onDone,
}: {
  name: string;
  kind: FileKind;
  className?: string;
  onDone: (name: string | null) => void;
}) {
  const settled = useRef(false);
  const finish = (value: string | null): void => {
    if (settled.current) return;
    settled.current = true;
    const next = value === null ? null : withExtension(value, kind);
    onDone(next === name ? null : next);
  };
  return (
    <input
      // oxlint-disable-next-line jsx-a11y/no-autofocus -- the user just chose Rename
      autoFocus
      className={className ?? "name-field"}
      aria-label="File name"
      defaultValue={stemOf(name)}
      onFocus={(event) => event.currentTarget.select()}
      onKeyDown={(event) => {
        if (event.key === "Enter") finish(event.currentTarget.value);
        if (event.key === "Escape") finish(null);
        event.stopPropagation();
      }}
      onBlur={(event) => finish(event.currentTarget.value)}
    />
  );
}
