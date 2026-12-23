import workerSource from "virtual:sheet-worker";
import { EngineRequest, EngineResult, SheetEngine } from "./engine";

interface Pending {
    req: EngineRequest;
    resolve: (r: EngineResult) => void;
    reject: (e: Error) => void;
}

/**
 * Runs the sheet engine in a Web Worker started from a blob URL. If the app's Content Security
 * Policy does not allow blob workers, it falls back to running the same engine on the main thread.
 */
export class SheetEngineClient {
    private worker?: Worker;
    private fallback?: SheetEngine;
    private ready = false;
    private seq = 0;
    private readonly pending = new Map<number, Pending>();

    /** true when work runs off the main thread */
    get usesWorker(): boolean {
        return !!this.worker && !this.fallback;
    }

    constructor() {
        try {
            const url = URL.createObjectURL(new Blob([workerSource], { type: "text/javascript" }));
            const worker = new Worker(url);
            this.worker = worker;
            worker.onmessage = (
                e: MessageEvent<{ id: number; ok: boolean; result?: EngineResult; error?: string }>
            ) => {
                this.ready = true;
                URL.revokeObjectURL(url);
                const call = this.pending.get(e.data.id);
                if (!call) {
                    return;
                }
                this.pending.delete(e.data.id);
                if (e.data.ok) {
                    call.resolve(e.data.result ?? {});
                } else {
                    call.reject(new Error(e.data.error));
                }
            };
            worker.onerror = () => {
                if (!this.ready) {
                    this.switchToFallback();
                }
            };
            // a ping detects workers blocked by CSP early
            this.call({ type: "ping" }).catch(() => undefined);
        } catch {
            this.fallback = new SheetEngine();
        }
    }

    private switchToFallback(): void {
        if (this.fallback) {
            return;
        }
        console.warn(
            "MX SmartSheet: Web Workers are not available (Content Security Policy?); running on the main thread."
        );
        this.worker?.terminate();
        this.fallback = new SheetEngine();
        const calls = Array.from(this.pending.values());
        this.pending.clear();
        calls.forEach(call => this.runFallback(call.req).then(call.resolve, call.reject));
    }

    private async runFallback(req: EngineRequest): Promise<EngineResult> {
        // give the browser a frame to paint progress before blocking work
        await new Promise(resolve => setTimeout(resolve, 30));
        return (await this.fallback!.handle(req)).result;
    }

    call(req: EngineRequest): Promise<EngineResult> {
        if (this.fallback || !this.worker) {
            this.fallback ??= new SheetEngine();
            return this.runFallback(req);
        }
        const id = ++this.seq;
        return new Promise<EngineResult>((resolve, reject) => {
            this.pending.set(id, { req, resolve, reject });
            // data is copied (not transferred) so a fallback can still use it
            this.worker!.postMessage({ id, req });
        });
    }

    terminate(): void {
        this.worker?.terminate();
        this.pending.forEach(call => call.reject(new Error("terminated")));
        this.pending.clear();
    }
}
