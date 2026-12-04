/** A small JavaScript highlighter; its output is escaped, so safe in {@html}. */

const KEYWORDS = new Set(
  ("await async break case catch class const continue debugger default delete do else export extends " +
    "finally for from function if import in instanceof let new of return static super switch this throw " +
    "try typeof var void while with yield").split(" "),
);
const CONSTANTS = new Set(["true", "false", "null", "undefined", "NaN", "Infinity"]);

const TOKEN =
  /(\/\/[^\n]*|\/\*[\s\S]*?\*\/)|("(?:\\.|[^"\\\n])*"|'(?:\\.|[^'\\\n])*'|`(?:\\.|[^`\\])*`)|(\b\d[\d_]*(?:\.\d+)?(?:e[+-]?\d+)?n?\b|\b0x[\da-f]+\b)|([A-Za-z_$][\w$]*)(\s*\()?|([=+\-*/%!<>&|^~?:]+)/gi;

const escape = (text: string) => text.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
const span = (kind: string, text: string) => '<span class="syntax-' + kind + '">' + escape(text) + "</span>";

export function highlightJs(source: string): string {
  let out = "";
  let last = 0;
  for (const match of source.matchAll(TOKEN)) {
    const at = match.index ?? 0;
    out += escape(source.slice(last, at));
    last = at + match[0].length;
    const [, comment, string, number, word, call, operator] = match;
    if (comment) out += span("comment", comment);
    else if (string) out += span("string", string);
    else if (number) out += span("number", number);
    else if (word) {
      const kind = KEYWORDS.has(word)
        ? "keyword"
        : CONSTANTS.has(word)
          ? "constant"
          : call
            ? "function"
            : /^[A-Z]/.test(word)
              ? "type"
              : null;
      out += (kind ? span(kind, word) : escape(word)) + (call ?? "");
    } else if (operator) out += span("operator", operator);
  }
  return out + escape(source.slice(last));
}
