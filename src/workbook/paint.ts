import { BorderSide, CellFormat } from "../xlsx/types";

/* Sizes: Excel row heights are points, column widths are characters of the default font. */
export const PX_PER_PT = 96 / 72;
export const charsToPx = (chars: number): number => Math.max(8, Math.round(chars * 7 + 5));
export const pxToChars = (px: number): number => Math.max(0.5, Math.round(((px - 5) / 7) * 100) / 100);

export interface PaintCell {
    text: string;
    format: CellFormat;
    /** number-like content (right aligned by default) */
    numeric: boolean;
    error: boolean;
    bool: boolean;
    /** color from the number format ([Red] etc.) */
    color?: string;
    /** area to lay the text out in (merged cells); defaults to the cell rect */
    layout?: { x: number; y: number; width: number; height: number };
}

export interface PaintOptions {
    zoom: number;
    defaultFont: string;
    textColor: string;
    selected: boolean;
    edited: boolean;
    /** translucent selection color drawn over the fill */
    overlay?: string;
    spellingError?: boolean;
}

const fontCache = new Map<string, string>();

export function fontString(f: CellFormat, zoom: number, fallback: string): string {
    const key = `${f.fontName}|${f.fontSize}|${f.bold}|${f.italic}|${zoom}|${fallback}`;
    let font = fontCache.get(key);
    if (!font) {
        const size = Math.max(4, (f.fontSize ?? 11) * PX_PER_PT * zoom);
        const family = f.fontName ? `"${f.fontName}", ${fallback}` : fallback;
        font = `${f.italic ? "italic " : ""}${f.bold ? "700 " : ""}${size.toFixed(1)}px ${family}`;
        if (fontCache.size > 2000) {
            fontCache.clear();
        }
        fontCache.set(key, font);
    }
    return font;
}

function borderWidth(side: BorderSide): number {
    switch (side.style) {
        case "medium":
        case "mediumDashed":
        case "mediumDashDot":
        case "mediumDashDotDot":
        case "slantDashDot":
            return 2;
        case "thick":
        case "double":
            return 3;
        default:
            return 1;
    }
}

function dash(side: BorderSide): number[] {
    switch (side.style) {
        case "dashed":
        case "mediumDashed":
            return [4, 2];
        case "dotted":
        case "hair":
            return [1, 1];
        case "dashDot":
        case "mediumDashDot":
            return [4, 2, 1, 2];
        case "dashDotDot":
        case "mediumDashDotDot":
            return [4, 2, 1, 2, 1, 2];
        default:
            return [];
    }
}

function drawBorder(
    ctx: CanvasRenderingContext2D,
    side: BorderSide | undefined,
    x1: number,
    y1: number,
    x2: number,
    y2: number
): void {
    if (!side || side.style === "none") {
        return;
    }
    ctx.save();
    ctx.strokeStyle = side.color ?? "#000000";
    ctx.lineWidth = borderWidth(side);
    ctx.setLineDash(dash(side));
    ctx.beginPath();
    if (side.style === "double") {
        ctx.lineWidth = 1;
        const vertical = x1 === x2;
        ctx.moveTo(x1 + (vertical ? -1 : 0), y1 + (vertical ? 0 : -1));
        ctx.lineTo(x2 + (vertical ? -1 : 0), y2 + (vertical ? 0 : -1));
        ctx.moveTo(x1 + (vertical ? 1 : 0), y1 + (vertical ? 0 : 1));
        ctx.lineTo(x2 + (vertical ? 1 : 0), y2 + (vertical ? 0 : 1));
    } else {
        ctx.moveTo(x1, y1);
        ctx.lineTo(x2, y2);
    }
    ctx.stroke();
    ctx.restore();
}

/** Splits text into lines that fit `width` (word wrap, honouring explicit line breaks). */
export function wrapLines(ctx: CanvasRenderingContext2D, text: string, width: number): string[] {
    const out: string[] = [];
    text.split(/\r?\n/).forEach(paragraph => {
        const words = paragraph.split(/(\s+)/);
        let line = "";
        words.forEach(word => {
            const candidate = line + word;
            if (line && ctx.measureText(candidate).width > width) {
                out.push(line.trimEnd());
                line = word.trimStart();
                // break very long words
                while (line && ctx.measureText(line).width > width && line.length > 1) {
                    let cut = line.length - 1;
                    while (cut > 1 && ctx.measureText(line.slice(0, cut)).width > width) {
                        cut--;
                    }
                    out.push(line.slice(0, cut));
                    line = line.slice(cut);
                }
            } else {
                line = candidate;
            }
        });
        out.push(line);
    });
    return out;
}

/**
 * Paints a cell like a spreadsheet: fill, text with font/color/alignment/wrap/indent, borders.
 * The canvas is clipped to `rect`; `cell.layout` (merged area) may extend beyond it.
 */
export function paintCell(
    ctx: CanvasRenderingContext2D,
    rect: { x: number; y: number; width: number; height: number },
    cell: PaintCell,
    opts: PaintOptions
): void {
    const f = cell.format;
    ctx.save();
    ctx.beginPath();
    ctx.rect(rect.x, rect.y, rect.width, rect.height);
    ctx.clip();

    if (f.fill) {
        ctx.fillStyle = f.fill;
        ctx.fillRect(rect.x, rect.y, rect.width, rect.height);
        if (opts.overlay) {
            ctx.fillStyle = opts.overlay;
            ctx.fillRect(rect.x, rect.y, rect.width, rect.height);
        }
    }
    if (opts.edited) {
        // changed since opening: small corner mark
        ctx.fillStyle = "#F2B705";
        ctx.beginPath();
        ctx.moveTo(rect.x + rect.width - 6, rect.y);
        ctx.lineTo(rect.x + rect.width, rect.y);
        ctx.lineTo(rect.x + rect.width, rect.y + 6);
        ctx.fill();
    }

    if (cell.text) {
        const area = cell.layout ?? rect;
        const zoom = opts.zoom;
        ctx.font = fontString(f, zoom, opts.defaultFont);
        ctx.fillStyle = cell.error ? "#B3261E" : cell.color ?? f.color ?? opts.textColor;
        const pad = 3 * zoom + (f.indent ?? 0) * 9 * zoom;
        const h =
            f.hAlign && f.hAlign !== "general"
                ? f.hAlign
                : cell.numeric
                ? "right"
                : cell.bool || cell.error
                ? "center"
                : "left";
        const v = f.vAlign ?? "bottom";
        const size = (f.fontSize ?? 11) * PX_PER_PT * zoom;
        const lineHeight = size * 1.25;
        const width = area.width - pad * 2;
        let lines: string[];
        if (f.wrap) {
            lines = wrapLines(ctx, cell.text, Math.max(4, width));
        } else {
            lines = [cell.text.replace(/\r?\n/g, " ")];
            if (cell.numeric && !cell.layout && ctx.measureText(lines[0]).width > width + pad) {
                lines = ["#".repeat(Math.max(1, Math.floor(width / Math.max(1, ctx.measureText("#").width))))];
            }
        }
        const blockHeight = lines.length * lineHeight;
        let y =
            v === "top"
                ? area.y + 2 * zoom
                : v === "center" || v === "justify" || v === "distributed"
                ? area.y + (area.height - blockHeight) / 2
                : area.y + area.height - blockHeight - 2 * zoom;
        ctx.textBaseline = "middle";
        const align = h === "center" || h === "centerContinuous" ? "center" : h === "right" ? "right" : "left";
        ctx.textAlign = align;
        const x =
            align === "center" ? area.x + area.width / 2 : align === "right" ? area.x + area.width - pad : area.x + pad;
        for (const line of lines) {
            const mid = y + lineHeight / 2;
            ctx.fillText(line, x, mid);
            if (f.underline || f.strike) {
                const w = ctx.measureText(line).width;
                const start = align === "center" ? x - w / 2 : align === "right" ? x - w : x;
                ctx.fillRect(start, f.underline ? mid + size * 0.45 : mid, w, Math.max(1, zoom));
            }
            if (opts.spellingError) {
                const w = ctx.measureText(line).width;
                const start = align === "center" ? x - w / 2 : align === "right" ? x - w : x;
                ctx.save();
                ctx.strokeStyle = "#D93025";
                ctx.lineWidth = 1;
                ctx.setLineDash([2, 2]);
                ctx.beginPath();
                ctx.moveTo(start, mid + size * 0.55);
                ctx.lineTo(start + w, mid + size * 0.55);
                ctx.stroke();
                ctx.restore();
            }
            y += lineHeight;
        }
    }

    ctx.restore();

    const x0 = rect.x + 0.5;
    const y0 = rect.y + 0.5;
    const x1 = rect.x + rect.width - 0.5;
    const y1 = rect.y + rect.height - 0.5;
    drawBorder(ctx, f.top, x0 - 0.5, y0, x1 + 0.5, y0);
    drawBorder(ctx, f.bottom, x0 - 0.5, y1, x1 + 0.5, y1);
    drawBorder(ctx, f.left, x0, y0 - 0.5, x0, y1 + 0.5);
    drawBorder(ctx, f.right, x1, y0 - 0.5, x1, y1 + 0.5);
}

/** Height in points a wrapped text needs in a column of the given width (px at zoom 1). */
export function measureWrappedHeight(
    ctx: CanvasRenderingContext2D,
    text: string,
    f: CellFormat,
    widthPx: number,
    fallbackFont: string
): number {
    ctx.font = fontString(f, 1, fallbackFont);
    const lines = f.wrap ? wrapLines(ctx, text, Math.max(4, widthPx - 6)).length : 1;
    const size = (f.fontSize ?? 11) * PX_PER_PT;
    return Math.ceil(((lines * size * 1.25 + 4) / PX_PER_PT) * 4) / 4;
}

/** Text width in px (zoom 1) for AutoFit column width. */
export function measureText(ctx: CanvasRenderingContext2D, text: string, f: CellFormat, fallbackFont: string): number {
    ctx.font = fontString(f, 1, fallbackFont);
    return ctx.measureText(text).width;
}
