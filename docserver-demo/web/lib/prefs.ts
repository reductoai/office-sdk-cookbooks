/** View preferences survive reloads so a relayout never yanks the reader back. */
const KEY = "docx-agent-prefs";

export type Prefs = {
  /** Activity pane width in px; the splitter writes it, the stage reads it. */
  chatWidth: number;
  /** Auto-scroll the editor to wherever the agent is editing. */
  followEdits: boolean;
  /** The activity pane is folded away; the editor takes the whole stage. */
  chatHidden: boolean;
};

const DEFAULTS: Prefs = {
  chatWidth: 432,
  followEdits: true,
  chatHidden: false,
};

export function loadPrefs(): Prefs {
  try {
    const raw = localStorage.getItem(KEY);
    if (!raw) return { ...DEFAULTS };
    const saved = JSON.parse(raw) as Partial<Prefs>;
    return { ...DEFAULTS, ...saved };
  } catch {
    return { ...DEFAULTS };
  }
}

export function savePrefs(patch: Partial<Prefs>): void {
  try {
    localStorage.setItem(KEY, JSON.stringify({ ...loadPrefs(), ...patch }));
  } catch {
    /* private mode or quota: preferences are best-effort */
  }
}
