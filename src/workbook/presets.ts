import { CellFormat } from "../xlsx/types";

/** Predefined cell styles, modelled on the usual spreadsheet gallery. */
export interface CellStylePreset {
    name: string;
    group: "Good, Bad and Neutral" | "Data and Model" | "Titles and Headings" | "Themed" | "Number Format";
    /** properties to set; font, fill and borders not listed are reset */
    format: Partial<CellFormat>;
    /** number formats only change the number format */
    numberOnly?: boolean;
}

const thin = (color = "#7F7F7F"): { style: string; color: string } => ({ style: "thin", color });

export const CELL_STYLES: CellStylePreset[] = [
    { name: "Normal", group: "Good, Bad and Neutral", format: {} },
    { name: "Bad", group: "Good, Bad and Neutral", format: { fill: "#FFC7CE", color: "#9C0006" } },
    { name: "Good", group: "Good, Bad and Neutral", format: { fill: "#C6EFCE", color: "#006100" } },
    { name: "Neutral", group: "Good, Bad and Neutral", format: { fill: "#FFEB9C", color: "#9C5700" } },

    {
        name: "Calculation",
        group: "Data and Model",
        format: {
            fill: "#F2F2F2",
            color: "#FA7D00",
            bold: true,
            top: thin(),
            bottom: thin(),
            left: thin(),
            right: thin()
        }
    },
    {
        name: "Check Cell",
        group: "Data and Model",
        format: {
            fill: "#A5A5A5",
            color: "#FFFFFF",
            bold: true,
            top: { style: "double", color: "#3F3F3F" },
            bottom: { style: "double", color: "#3F3F3F" },
            left: { style: "double", color: "#3F3F3F" },
            right: { style: "double", color: "#3F3F3F" }
        }
    },
    { name: "Explanatory", group: "Data and Model", format: { color: "#7F7F7F", italic: true } },
    {
        name: "Input",
        group: "Data and Model",
        format: { fill: "#FFCC99", color: "#3F3F76", top: thin(), bottom: thin(), left: thin(), right: thin() }
    },
    {
        name: "Linked Cell",
        group: "Data and Model",
        format: { color: "#FA7D00", bottom: { style: "double", color: "#FF8001" } }
    },
    {
        name: "Note",
        group: "Data and Model",
        format: {
            fill: "#FFFFCC",
            top: thin("#B2B2B2"),
            bottom: thin("#B2B2B2"),
            left: thin("#B2B2B2"),
            right: thin("#B2B2B2")
        }
    },
    {
        name: "Output",
        group: "Data and Model",
        format: {
            fill: "#F2F2F2",
            color: "#3F3F3F",
            bold: true,
            top: thin("#3F3F3F"),
            bottom: thin("#3F3F3F"),
            left: thin("#3F3F3F"),
            right: thin("#3F3F3F")
        }
    },
    { name: "Warning Text", group: "Data and Model", format: { color: "#FF0000" } },

    {
        name: "Title",
        group: "Titles and Headings",
        format: { fontName: "Calibri Light", fontSize: 18, color: "#44546A" }
    },
    {
        name: "Heading 1",
        group: "Titles and Headings",
        format: { fontSize: 15, bold: true, color: "#44546A", bottom: { style: "thick", color: "#4472C4" } }
    },
    {
        name: "Heading 2",
        group: "Titles and Headings",
        format: { fontSize: 13, bold: true, color: "#44546A", bottom: { style: "thick", color: "#A2B8E1" } }
    },
    {
        name: "Heading 3",
        group: "Titles and Headings",
        format: { bold: true, color: "#44546A", bottom: { style: "medium", color: "#8EA9DB" } }
    },
    { name: "Heading 4", group: "Titles and Headings", format: { bold: true, color: "#44546A" } },
    {
        name: "Total",
        group: "Titles and Headings",
        format: { bold: true, top: { style: "thin", color: "#4472C4" }, bottom: { style: "double", color: "#4472C4" } }
    },

    { name: "Accent 1", group: "Themed", format: { fill: "#4472C4", color: "#FFFFFF" } },
    { name: "Accent 2", group: "Themed", format: { fill: "#ED7D31", color: "#FFFFFF" } },
    { name: "Accent 3", group: "Themed", format: { fill: "#A5A5A5", color: "#FFFFFF" } },
    { name: "Accent 4", group: "Themed", format: { fill: "#FFC000", color: "#FFFFFF" } },
    { name: "Accent 5", group: "Themed", format: { fill: "#5B9BD5", color: "#FFFFFF" } },
    { name: "Accent 6", group: "Themed", format: { fill: "#70AD47", color: "#FFFFFF" } },
    { name: "20% - Accent 1", group: "Themed", format: { fill: "#D9E1F2" } },
    { name: "20% - Accent 2", group: "Themed", format: { fill: "#FCE4D6" } },
    { name: "20% - Accent 6", group: "Themed", format: { fill: "#E2EFDA" } },

    { name: "Comma", group: "Number Format", format: { numFmtId: 4, numFmt: "#,##0.00" }, numberOnly: true },
    { name: "Comma [0]", group: "Number Format", format: { numFmtId: 3, numFmt: "#,##0" }, numberOnly: true },
    { name: "Currency", group: "Number Format", format: { numFmtId: 164, numFmt: '"$"#,##0.00' }, numberOnly: true },
    { name: "Percent", group: "Number Format", format: { numFmtId: 9, numFmt: "0%" }, numberOnly: true }
];

/** Applies a preset to a format: keeps number format and alignment, replaces font/fill/borders. */
export function applyPreset(f: CellFormat, preset: CellStylePreset): CellFormat {
    if (preset.numberOnly) {
        return { ...f, numFmtId: preset.format.numFmtId ?? 0, numFmt: preset.format.numFmt };
    }
    return {
        numFmtId: f.numFmtId,
        numFmt: f.numFmt,
        hAlign: f.hAlign,
        vAlign: f.vAlign,
        wrap: f.wrap,
        indent: f.indent,
        fontName: f.fontName,
        fontSize: f.fontSize,
        ...preset.format
    };
}

export const FONT_NAMES = [
    "Calibri",
    "Calibri Light",
    "Arial",
    "Times New Roman",
    "Cambria",
    "Aptos",
    "Verdana",
    "Tahoma",
    "Georgia",
    "Segoe UI",
    "Courier New",
    "Trebuchet MS"
];

export const FONT_SIZES = [8, 9, 10, 11, 12, 14, 16, 18, 20, 22, 24, 26, 28, 36, 48, 72];

export const PALETTE = [
    ["#FFFFFF", "#000000", "#E7E6E6", "#44546A", "#4472C4", "#ED7D31", "#A5A5A5", "#FFC000", "#5B9BD5", "#70AD47"],
    ["#F2F2F2", "#7F7F7F", "#D0CECE", "#D6DCE4", "#D9E1F2", "#FCE4D6", "#EDEDED", "#FFF2CC", "#DDEBF7", "#E2EFDA"],
    ["#D9D9D9", "#595959", "#AEAAAA", "#ACB9CA", "#B4C6E7", "#F8CBAD", "#DBDBDB", "#FFE699", "#BDD7EE", "#C6E0B4"],
    ["#BFBFBF", "#404040", "#757171", "#8497B0", "#8EA9DB", "#F4B084", "#C9C9C9", "#FFD966", "#9BC2E6", "#A9D08E"],
    ["#A6A6A6", "#262626", "#3A3838", "#333F4F", "#305496", "#C65911", "#7B7B7B", "#BF8F00", "#2F75B5", "#548235"],
    ["#C00000", "#FF0000", "#FFC000", "#FFFF00", "#92D050", "#00B050", "#00B0F0", "#0070C0", "#002060", "#7030A0"]
];

export const NUMBER_FORMATS: Array<{ label: string; numFmtId: number; numFmt?: string }> = [
    { label: "General", numFmtId: 0 },
    { label: "Number", numFmtId: 2, numFmt: "0.00" },
    { label: "Comma", numFmtId: 4, numFmt: "#,##0.00" },
    { label: "Currency", numFmtId: 164, numFmt: '"$"#,##0.00' },
    { label: "Accounting", numFmtId: 44, numFmt: '_("$"* #,##0.00_);_("$"* \\(#,##0.00\\);_("$"* "-"??_);_(@_)' },
    { label: "Short date", numFmtId: 14, numFmt: "yyyy-mm-dd" },
    { label: "Long date", numFmtId: 165, numFmt: "dddd, mmmm d, yyyy" },
    { label: "Time", numFmtId: 21, numFmt: "h:mm:ss" },
    { label: "Date and time", numFmtId: 22, numFmt: "yyyy-mm-dd h:mm" },
    { label: "Percentage", numFmtId: 10, numFmt: "0.00%" },
    { label: "Fraction", numFmtId: 12, numFmt: "# ?/?" },
    { label: "Scientific", numFmtId: 11, numFmt: "0.00E+00" },
    { label: "Text", numFmtId: 49, numFmt: "@" }
];
