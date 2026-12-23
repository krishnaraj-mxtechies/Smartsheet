import { createElement, Fragment, ReactElement, ReactNode, useEffect, useRef, useState } from "react";
import { PALETTE } from "../presets";

/* ------------------------------------------------------------------ */
/* Icons (16 × 16, stroke based)                                       */
/* ------------------------------------------------------------------ */

const PATHS: Record<string, string> = {
    undo: "M5 4 2 7l3 3M2 7h7a4 4 0 0 1 0 8H7",
    redo: "M11 4l3 3-3 3M14 7H7a4 4 0 0 0 0 8h2",
    cut: "M4 13a2 2 0 1 0 0-.01M12 13a2 2 0 1 0 0-.01M5.5 11.5 12 2M10.5 11.5 4 2",
    copy: "M5 5h8v9H5zM3 11V2h8",
    paste: "M5 3H3v11h10V3h-2M6 2h4v2H6z",
    alignLeft: "M2 3h12M2 6h8M2 9h12M2 12h8",
    alignCenter: "M2 3h12M4 6h8M2 9h12M4 12h8",
    alignRight: "M2 3h12M6 6h8M2 9h12M6 12h8",
    alignTop: "M2 2h12M8 5v9M5 8l3-3 3 3",
    alignMiddle: "M2 8h12M8 2v4M8 10v4M6 4l2 2 2-2M6 12l2-2 2 2",
    alignBottom: "M2 14h12M8 2v9M5 8l3 3 3-3",
    wrap: "M2 3h12M2 7h10a2 2 0 0 1 0 4H8M10 9l-2 2 2 2M2 11h3",
    merge: "M1 3h14v10H1zM4 8h8M10 6l2 2-2 2M6 6 4 8l2 2",
    indentMore: "M2 3h12M7 6h7M7 9h7M2 12h12M2 6l3 1.5L2 9",
    indentLess: "M2 3h12M7 6h7M7 9h7M2 12h12M5 6 2 7.5 5 9",
    border: "M2 2h12v12H2zM2 8h12M8 2v12",
    fill: "M3 8 8 3l5 5-5 5zM13 10s1.5 2 1.5 3a1.5 1.5 0 0 1-3 0c0-1 1.5-3 1.5-3",
    sortAsc: "M4 2v12M1 11l3 3 3-3M9 3h5M9 7h4M9 11h3",
    sortDesc: "M4 2v12M1 11l3 3 3-3M9 3h3M9 7h4M9 11h5",
    filter: "M2 3h12l-5 6v4l-2 1V9z",
    clearFilter: "M2 3h12l-5 6v4l-2 1V9zM11 11l4 4M15 11l-4 4",
    search: "M7 3a4 4 0 1 0 0 8 4 4 0 0 0 0-8M10 10l4 4",
    sigma: "M12 3H4l4 5-4 5h8",
    fx: "M9 3H7.5A1.5 1.5 0 0 0 6 4.5V14M4 7h5M10 8l4 5M14 8l-4 5",
    freeze: "M2 2h12v12H2zM2 6h12M6 2v12",
    zoomIn: "M7 3a4 4 0 1 0 0 8 4 4 0 0 0 0-8M10 10l4 4M5 7h4M7 5v4",
    zoomOut: "M7 3a4 4 0 1 0 0 8 4 4 0 0 0 0-8M10 10l4 4M5 7h4",
    pivot: "M2 2h12v12H2zM2 6h12M6 2v12M9 9h3v3",
    duplicates: "M3 3h7v7H3zM6 6h7v7H6z",
    flash: "M9 1 3 9h4l-1 6 6-8H8z",
    spell: "M2 11 5 3l3 8M3 8.5h4M9 10l2 2 4-5",
    rows: "M2 3h12v3H2zM2 9h12v3H2z",
    cols: "M3 2h3v12H3zM9 2h3v12H9z",
    insert: "M8 3v10M3 8h10",
    remove: "M3 8h10",
    format: "M3 3h10v3H3zM3 9h4v4H3zM9 9h4v4H9z",
    eraser: "M6 13h8M3 10l6-6 4 4-5 5H5z",
    open: "M2 4h4l1 1h7v8H2z",
    save: "M3 2h8l2 2v10H3zM5 2v4h5V2M5 14V9h6v5",
    download: "M8 2v8M5 7l3 3 3-3M3 13h10",
    newDoc: "M4 2h5l3 3v9H4zM9 2v3h3",
    send: "M2 8 14 2l-3 12-3-5z",
    sheet: "M2 2h12v12H2zM2 6h12M2 10h12M6 2v12",
    grid: "M2 2h12v12H2zM2 6h12M2 10h12M6 2v12M10 2v12",
    eye: "M1 8s3-5 7-5 7 5 7 5-3 5-7 5-7-5-7-5M8 6a2 2 0 1 0 0 4 2 2 0 0 0 0-4",
    styles: "M2 3h5v4H2zM9 3h5v4H9zM2 9h5v4H2zM9 9h5v4H9z",
    numberFormat: "M3 13 6 3M10 13l3-10M2 6h12M2 10h12"
};

export function Icon({ name, size = 16 }: { name: string; size?: number }): ReactElement {
    return (
        <svg
            className="mx-ss-icon"
            width={size}
            height={size}
            viewBox="0 0 16 16"
            fill="none"
            stroke="currentColor"
            strokeWidth={1.4}
            strokeLinecap="round"
            strokeLinejoin="round"
            aria-hidden="true"
        >
            <path d={PATHS[name] ?? ""} />
        </svg>
    );
}

/* ------------------------------------------------------------------ */
/* Buttons and dropdowns                                               */
/* ------------------------------------------------------------------ */

interface ToolButtonProps {
    icon?: string;
    label?: ReactNode;
    title: string;
    onClick: () => void;
    active?: boolean;
    disabled?: boolean;
    large?: boolean;
    className?: string;
}

export function ToolButton(props: ToolButtonProps): ReactElement {
    return (
        <button
            type="button"
            className={`mx-ss-tool${props.large ? " mx-ss-tool-large" : ""}${props.active ? " active" : ""} ${
                props.className ?? ""
            }`}
            title={props.title}
            aria-label={props.title}
            aria-pressed={props.active === undefined ? undefined : props.active}
            disabled={props.disabled}
            onMouseDown={e => e.preventDefault()}
            onClick={props.onClick}
        >
            {props.icon && <Icon name={props.icon} size={props.large ? 22 : 16} />}
            {props.label !== undefined && <span className="mx-ss-tool-label">{props.label}</span>}
        </button>
    );
}

interface DropdownProps {
    icon?: string;
    label?: ReactNode;
    title: string;
    disabled?: boolean;
    large?: boolean;
    /** main button action; when set, the arrow opens the menu separately (split button) */
    onClick?: () => void;
    children: (close: () => void) => ReactNode;
    className?: string;
}

export function Dropdown(props: DropdownProps): ReactElement {
    const [open, setOpen] = useState(false);
    const ref = useRef<HTMLDivElement>(null);
    useEffect(() => {
        if (!open) {
            return;
        }
        const onDown = (e: MouseEvent): void => {
            if (ref.current && !ref.current.contains(e.target as Node)) {
                setOpen(false);
            }
        };
        const onKey = (e: KeyboardEvent): void => {
            if (e.key === "Escape") {
                setOpen(false);
            }
        };
        document.addEventListener("mousedown", onDown);
        document.addEventListener("keydown", onKey);
        return () => {
            document.removeEventListener("mousedown", onDown);
            document.removeEventListener("keydown", onKey);
        };
    }, [open]);
    const close = (): void => setOpen(false);
    const icon = props.icon && <Icon name={props.icon} size={props.large ? 22 : 16} />;
    return (
        <div className={`mx-ss-dropdown ${props.className ?? ""}`} ref={ref}>
            {props.onClick ? (
                <div className={`mx-ss-split${props.large ? " mx-ss-tool-large" : ""}`}>
                    <button
                        type="button"
                        className="mx-ss-tool"
                        title={props.title}
                        aria-label={props.title}
                        disabled={props.disabled}
                        onMouseDown={e => e.preventDefault()}
                        onClick={props.onClick}
                    >
                        {icon}
                        {props.label !== undefined && <span className="mx-ss-tool-label">{props.label}</span>}
                    </button>
                    <button
                        type="button"
                        className="mx-ss-tool mx-ss-arrow"
                        title={`${props.title} options`}
                        aria-label={`${props.title} options`}
                        aria-haspopup="menu"
                        aria-expanded={open}
                        disabled={props.disabled}
                        onMouseDown={e => e.preventDefault()}
                        onClick={() => setOpen(o => !o)}
                    >
                        ▾
                    </button>
                </div>
            ) : (
                <button
                    type="button"
                    className={`mx-ss-tool${props.large ? " mx-ss-tool-large" : ""}`}
                    title={props.title}
                    aria-label={props.title}
                    aria-haspopup="menu"
                    aria-expanded={open}
                    disabled={props.disabled}
                    onMouseDown={e => e.preventDefault()}
                    onClick={() => setOpen(o => !o)}
                >
                    {icon}
                    {props.label !== undefined && <span className="mx-ss-tool-label">{props.label}</span>}
                    <span className="mx-ss-caret">▾</span>
                </button>
            )}
            {open && (
                <div className="mx-ss-popover" role="menu">
                    {props.children(close)}
                </div>
            )}
        </div>
    );
}

export function MenuItem(props: {
    onClick: () => void;
    children: ReactNode;
    disabled?: boolean;
    shortcut?: string;
    icon?: string;
    checked?: boolean;
}): ReactElement {
    return (
        <button
            type="button"
            role="menuitem"
            className="mx-ss-menuitem"
            disabled={props.disabled}
            onMouseDown={e => e.preventDefault()}
            onClick={props.onClick}
        >
            <span className="mx-ss-menuitem-icon">
                {props.checked ? "✓" : props.icon ? <Icon name={props.icon} /> : null}
            </span>
            <span className="mx-ss-menuitem-text">{props.children}</span>
            {props.shortcut && <span className="mx-ss-menuitem-shortcut">{props.shortcut}</span>}
        </button>
    );
}

export function MenuSeparator(): ReactElement {
    return <div className="mx-ss-menu-sep" role="separator" />;
}

export function MenuHeading({ children }: { children: ReactNode }): ReactElement {
    return <div className="mx-ss-menu-heading">{children}</div>;
}

/** Palette with "automatic/no color", theme colors and a custom color input. */
export function ColorPicker(props: { noneLabel: string; onPick: (color: string | undefined) => void }): ReactElement {
    return (
        <div className="mx-ss-colors">
            <button
                type="button"
                className="mx-ss-menuitem"
                onMouseDown={e => e.preventDefault()}
                onClick={() => props.onPick(undefined)}
            >
                <span className="mx-ss-menuitem-icon">
                    <span className="mx-ss-swatch mx-ss-swatch-none" />
                </span>
                <span className="mx-ss-menuitem-text">{props.noneLabel}</span>
            </button>
            <div className="mx-ss-palette">
                {PALETTE.map((row, i) => (
                    <div key={i} className="mx-ss-palette-row">
                        {row.map(color => (
                            <button
                                key={color}
                                type="button"
                                className="mx-ss-swatch"
                                style={{ background: color }}
                                title={color}
                                aria-label={color}
                                onMouseDown={e => e.preventDefault()}
                                onClick={() => props.onPick(color)}
                            />
                        ))}
                    </div>
                ))}
            </div>
            <label className="mx-ss-custom-color">
                More colors… <input type="color" onChange={e => props.onPick(e.target.value.toUpperCase())} />
            </label>
        </div>
    );
}

/* ------------------------------------------------------------------ */
/* Dialog                                                              */
/* ------------------------------------------------------------------ */

export function Dialog(props: {
    title: string;
    onClose: () => void;
    children: ReactNode;
    footer?: ReactNode;
    width?: number;
}): ReactElement {
    useEffect(() => {
        const onKey = (e: KeyboardEvent): void => {
            if (e.key === "Escape") {
                props.onClose();
            }
        };
        document.addEventListener("keydown", onKey);
        return () => document.removeEventListener("keydown", onKey);
    });
    return (
        <div className="mx-ss-dialog-backdrop" onMouseDown={e => e.target === e.currentTarget && props.onClose()}>
            <div
                className="mx-ss-dialog"
                role="dialog"
                aria-modal="true"
                aria-label={props.title}
                style={{ width: props.width ?? 420 }}
            >
                <div className="mx-ss-dialog-head">
                    <span>{props.title}</span>
                    <button type="button" className="mx-ss-dialog-close" aria-label="Close" onClick={props.onClose}>
                        ×
                    </button>
                </div>
                <div className="mx-ss-dialog-body">{props.children}</div>
                {props.footer && <div className="mx-ss-dialog-foot">{props.footer}</div>}
            </div>
        </div>
    );
}

export function Field(props: { label: string; children: ReactNode }): ReactElement {
    return (
        <label className="mx-ss-field">
            <span>{props.label}</span>
            {props.children}
        </label>
    );
}

export { Fragment };
