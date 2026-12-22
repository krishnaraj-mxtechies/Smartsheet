import { useCallback, useMemo, useRef, useState } from "react";
import type { CellEdit, PendingCell } from "./types";

export type PendingMap = ReadonlyMap<string, ReadonlyMap<number, PendingCell>>;

export interface ChangeTracker {
    pending: PendingMap;
    get: (rowId: string, col: number) => PendingCell | undefined;
    /** Applies a group of edits as one undoable step. */
    apply: (edits: Array<Omit<CellEdit, "before">>) => void;
    undo: () => void;
    redo: () => void;
    clear: () => void;
    /** Removes the pending changes of the given rows (after they were saved) and resets the history. */
    discardRows: (rowIds: string[]) => void;
    canUndo: boolean;
    canRedo: boolean;
    changedCellCount: number;
    changedRowIds: string[];
    errorCount: number;
}

const MAX_HISTORY = 200;

function setCell(map: Map<string, Map<number, PendingCell>>, rowId: string, col: number, cell?: PendingCell): void {
    let row = map.get(rowId);
    if (!cell) {
        row?.delete(col);
        if (row && row.size === 0) {
            map.delete(rowId);
        }
        return;
    }
    if (!row) {
        row = new Map();
        map.set(rowId, row);
    }
    row.set(col, cell);
}

function clone(map: PendingMap): Map<string, Map<number, PendingCell>> {
    const copy = new Map<string, Map<number, PendingCell>>();
    map.forEach((row, id) => copy.set(id, new Map(row)));
    return copy;
}

/**
 * Tracks pending (unsaved) cell changes with an undo/redo history.
 * An `after` of undefined means "back to the original value".
 */
export function useChangeTracker(): ChangeTracker {
    const [pending, setPendingState] = useState<PendingMap>(() => new Map());
    const pendingRef = useRef<PendingMap>(pending);
    const undoStack = useRef<CellEdit[][]>([]);
    const redoStack = useRef<CellEdit[][]>([]);
    const [historyVersion, setHistoryVersion] = useState(0);

    const commit = useCallback((next: PendingMap) => {
        pendingRef.current = next;
        setPendingState(next);
        setHistoryVersion(v => v + 1);
    }, []);

    const get = useCallback((rowId: string, col: number) => pending.get(rowId)?.get(col), [pending]);

    const apply = useCallback(
        (edits: Array<Omit<CellEdit, "before">>) => {
            if (edits.length === 0) {
                return;
            }
            const next = clone(pendingRef.current);
            const group: CellEdit[] = edits.map(edit => {
                const before = next.get(edit.rowId)?.get(edit.col);
                setCell(next, edit.rowId, edit.col, edit.after);
                return { ...edit, before };
            });
            undoStack.current.push(group);
            if (undoStack.current.length > MAX_HISTORY) {
                undoStack.current.shift();
            }
            redoStack.current = [];
            commit(next);
        },
        [commit]
    );

    const undo = useCallback(() => {
        const group = undoStack.current.pop();
        if (!group) {
            return;
        }
        const next = clone(pendingRef.current);
        [...group].reverse().forEach(edit => setCell(next, edit.rowId, edit.col, edit.before));
        redoStack.current.push(group);
        commit(next);
    }, [commit]);

    const redo = useCallback(() => {
        const group = redoStack.current.pop();
        if (!group) {
            return;
        }
        const next = clone(pendingRef.current);
        group.forEach(edit => setCell(next, edit.rowId, edit.col, edit.after));
        undoStack.current.push(group);
        commit(next);
    }, [commit]);

    const clear = useCallback(() => {
        undoStack.current = [];
        redoStack.current = [];
        commit(new Map());
    }, [commit]);

    const discardRows = useCallback(
        (rowIds: string[]) => {
            const next = clone(pendingRef.current);
            rowIds.forEach(id => next.delete(id));
            undoStack.current = [];
            redoStack.current = [];
            commit(next);
        },
        [commit]
    );

    const stats = useMemo(() => {
        let cells = 0;
        let errors = 0;
        pending.forEach(row =>
            row.forEach(cell => {
                cells++;
                if (cell.error) {
                    errors++;
                }
            })
        );
        return { cells, errors, rows: Array.from(pending.keys()) };
    }, [pending]);

    return {
        pending,
        get,
        apply,
        undo,
        redo,
        clear,
        discardRows,
        // historyVersion makes these re-evaluate after stack changes
        canUndo: historyVersion >= 0 && undoStack.current.length > 0,
        canRedo: historyVersion >= 0 && redoStack.current.length > 0,
        changedCellCount: stats.cells,
        changedRowIds: stats.rows,
        errorCount: stats.errors
    };
}
