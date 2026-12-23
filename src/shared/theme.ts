import type { Theme } from "@glideapps/glide-data-grid";

export function hexToRgba(color: string, alpha: number): string {
    const hex = color.trim().replace("#", "");
    const full =
        hex.length === 3
            ? hex
                  .split("")
                  .map(c => c + c)
                  .join("")
            : hex;
    if (!/^[0-9a-fA-F]{6}$/.test(full)) {
        return color;
    }
    const [r, g, b] = [0, 2, 4].map(i => parseInt(full.slice(i, i + 2), 16));
    return `rgba(${r}, ${g}, ${b}, ${alpha})`;
}

export function gridTheme(accentColor: string | undefined, fontFamily: string | undefined): Partial<Theme> {
    const accent = accentColor || "#264AE5";
    return {
        accentColor: accent,
        accentLight: hexToRgba(accent, 0.12),
        accentFg: "#FFFFFF",
        fontFamily: fontFamily ?? "Open Sans, Helvetica Neue, Helvetica, Arial, sans-serif",
        headerFontStyle: "600 13px",
        baseFontStyle: "13px",
        bgHeader: "#F7F8FA",
        bgHeaderHasFocus: hexToRgba(accent, 0.12),
        borderColor: "rgba(10, 19, 48, 0.12)"
    };
}

const PORTAL_ID = "portal";

/** Glide Data Grid renders its cell editors into a #portal element. */
export function ensurePortal(): void {
    if (!document.getElementById(PORTAL_ID)) {
        const portal = document.createElement("div");
        portal.id = PORTAL_ID;
        portal.className = "mx-smartsheet-portal";
        document.body.appendChild(portal);
    }
}
