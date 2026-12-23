import { useCallback, useEffect, useRef, useState } from "react";
import type { ActionValue, EditableValue } from "mendix";

/**
 * Sends a sequence of JSON payloads to the app, one at a time: for each payload the widget sets a
 * String attribute and executes an action (microflow / nanoflow), then waits until that action has
 * finished before sending the next one. This keeps each request small, so tens of thousands of rows
 * reach the server without one huge request or thousands of client objects.
 */

export interface PumpJob {
    label: string;
    count: number;
    /** Builds payload `index` lazily, so only one batch is in memory at a time. */
    payload: (index: number) => string;
    /** Executed once after the last payload. */
    complete?: ActionValue;
    onDone?: (sent: number) => void;
}

export interface PumpState {
    label: string;
    index: number;
    count: number;
}

interface Running {
    job: PumpJob;
    index: number;
    waiting: boolean;
    sawExecuting: boolean;
    sentAt: number;
    cancelled: boolean;
}

/** If an action never reports isExecuting (e.g. a very fast nanoflow), continue after this delay. */
const NO_SIGNAL_MS = 1500;

export function useActionPump(
    attribute: EditableValue<string> | undefined,
    action: ActionValue | undefined
): {
    available: boolean;
    state: PumpState | undefined;
    start: (job: PumpJob) => boolean;
    cancel: () => void;
} {
    const running = useRef<Running>();
    const [state, setState] = useState<PumpState>();
    const [tick, setTick] = useState(0);
    const available = !!attribute && !!action && !attribute.readOnly;

    const start = useCallback(
        (job: PumpJob) => {
            if (!available || running.current || job.count === 0) {
                return false;
            }
            running.current = { job, index: 0, waiting: false, sawExecuting: false, sentAt: 0, cancelled: false };
            setState({ label: job.label, index: 0, count: job.count });
            setTick(t => t + 1);
            return true;
        },
        [available]
    );

    const cancel = useCallback(() => {
        if (running.current) {
            running.current.cancelled = true;
            setTick(t => t + 1);
        }
    }, []);

    useEffect(() => {
        const run = running.current;
        if (!run || !attribute || !action) {
            return;
        }
        if (run.waiting) {
            if (action.isExecuting) {
                run.sawExecuting = true;
                return;
            }
            if (!run.sawExecuting && Date.now() - run.sentAt < NO_SIGNAL_MS) {
                const t = window.setTimeout(() => setTick(x => x + 1), 200);
                return () => window.clearTimeout(t);
            }
            run.waiting = false;
            run.index++;
        }
        if (run.cancelled || run.index >= run.job.count) {
            running.current = undefined;
            setState(undefined);
            if (!run.cancelled && run.job.complete?.canExecute) {
                run.job.complete.execute();
            }
            run.job.onDone?.(run.index);
            return;
        }
        if (!action.canExecute) {
            const t = window.setTimeout(() => setTick(x => x + 1), 300);
            return () => window.clearTimeout(t);
        }
        attribute.setValue(run.job.payload(run.index));
        run.waiting = true;
        run.sawExecuting = false;
        run.sentAt = Date.now();
        action.execute();
        setState({ label: run.job.label, index: run.index, count: run.job.count });
        const t = window.setTimeout(() => setTick(x => x + 1), 200);
        return () => window.clearTimeout(t);
    }, [action, attribute, tick]);

    return { available, state, start, cancel };
}
