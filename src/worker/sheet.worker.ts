/* Web Worker entry. Bundled separately by rollup.config.mjs (virtual:sheet-worker) and started from a blob URL. */
import { EngineRequest, SheetEngine } from "./engine";

const engine = new SheetEngine();
const scope = self as unknown as {
    onmessage: (e: MessageEvent<{ id: number; req: EngineRequest }>) => void;
    postMessage: (message: unknown, transfer?: Transferable[]) => void;
};

scope.onmessage = async e => {
    const { id, req } = e.data;
    try {
        const { result, transfer } = await engine.handle(req);
        scope.postMessage({ id, ok: true, result }, transfer);
    } catch (error) {
        scope.postMessage({ id, ok: false, error: (error as Error)?.message ?? String(error) });
    }
};
