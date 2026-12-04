import {
  Menu,
  MenuCheckboxItem,
  MenuContent,
  MenuGroupLabel,
  MenuItemIcon,
  MenuItemIndicator,
  MenuRadioGroup,
  MenuRadioItem,
  MenuTrigger,
} from "@ui-sdk/react/menu";
import { Check, FileText, type LucideIcon, Monitor, Moon, Sun } from "lucide-react";
import {
  setDarkCanvas,
  setTheme,
  type ThemeChoice,
  useDarkCanvas,
  useScheme,
  useThemeChoice,
} from "./theme.ts";

const THEME_ITEMS: readonly { value: ThemeChoice; label: string; icon: LucideIcon }[] = [
  { value: "system", label: "Match system", icon: Monitor },
  { value: "light", label: "Light", icon: Sun },
  { value: "dark", label: "Dark", icon: Moon },
];

/** The Appearance group, for any menu. */
export function ThemeGroup() {
  const choice = useThemeChoice();
  const darkCanvas = useDarkCanvas();
  const light = useScheme() === "light";
  return (
    <>
      <MenuRadioGroup value={choice} onValueChange={setTheme}>
        <MenuGroupLabel className="menu-label">Appearance</MenuGroupLabel>
        {THEME_ITEMS.map(({ value, label, icon: Icon }) => (
          <MenuRadioItem key={value} className="menu-item" value={value} closeOnSelect>
            <MenuItemIcon className="menu-icon">
              <Icon />
            </MenuItemIcon>
            <span className="menu-text">{label}</span>
            <MenuItemIndicator className="menu-check">
              <Check aria-hidden="true" />
            </MenuItemIndicator>
          </MenuRadioItem>
        ))}
      </MenuRadioGroup>
      <MenuCheckboxItem
        className="menu-item"
        value="dark-canvas"
        checked={darkCanvas}
        disabled={light}
        onCheckedChange={setDarkCanvas}
      >
        <MenuItemIcon className="menu-icon">
          <FileText />
        </MenuItemIcon>
        <span className="menu-text">Dark pages and sheets</span>
        <MenuItemIndicator className="menu-check">
          <Check aria-hidden="true" />
        </MenuItemIndicator>
      </MenuCheckboxItem>
    </>
  );
}

export function ThemeButton() {
  const Icon = useScheme() === "dark" ? Moon : Sun;
  return (
    <Menu>
      <MenuTrigger className="home-button" aria-label="Appearance" title="Appearance">
        <Icon aria-hidden="true" />
      </MenuTrigger>
      <MenuContent className="menu" side="bottom" align="end" sideOffset={8}>
        <ThemeGroup />
      </MenuContent>
    </Menu>
  );
}
