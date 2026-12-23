/** Reading and writing Mendix FileDocuments from the browser. */

interface MxDataApi {
    saveDocument?: (
        guid: string,
        name: string,
        params: Record<string, unknown>,
        blob: Blob,
        callback: () => void,
        error: (e: Error) => void
    ) => void;
}

function mxData(): MxDataApi | undefined {
    return (window as unknown as { mx?: { data?: MxDataApi } }).mx?.data;
}

/** The FileDocument's object id, taken from its file URL (".../file?guid=123&changedDate=..."). */
export function guidFromUri(uri: string | undefined): string | undefined {
    if (!uri) {
        return undefined;
    }
    const query = uri.slice(uri.indexOf("?") + 1);
    const guid = new URLSearchParams(query).get("guid");
    return guid && /^\d+$/.test(guid) ? guid : undefined;
}

export function canUploadDirectly(uri: string | undefined): boolean {
    return !!guidFromUri(uri) && typeof mxData()?.saveDocument === "function";
}

export async function fetchFile(uri: string, maxBytes: number): Promise<ArrayBuffer | undefined> {
    const response = await fetch(uri, { credentials: "include" });
    if (response.status === 404) {
        return undefined; // FileDocument without contents
    }
    if (!response.ok) {
        throw new Error(`Could not download the file (HTTP ${response.status}).`);
    }
    const length = Number(response.headers.get("content-length") || 0);
    if (length > maxBytes) {
        throw new Error(
            `The file is ${(length / 1048576).toFixed(1)} MB; the limit is ${(maxBytes / 1048576).toFixed(0)} MB.`
        );
    }
    const buffer = await response.arrayBuffer();
    if (buffer.byteLength > maxBytes) {
        throw new Error(`The file is larger than ${(maxBytes / 1048576).toFixed(0)} MB.`);
    }
    return buffer.byteLength === 0 ? undefined : buffer;
}

export const XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";

/** Uploads the bytes as the new contents of the FileDocument (single request, no client objects). */
export function uploadToFileDocument(uri: string, fileName: string, bytes: Uint8Array): Promise<void> {
    const guid = guidFromUri(uri);
    const api = mxData();
    if (!guid || !api?.saveDocument) {
        return Promise.reject(new Error("Direct upload is not available in this Mendix client."));
    }
    const type = /\.csv$/i.test(fileName) ? "text/csv" : XLSX_MIME;
    const blob = new Blob([bytes as BlobPart], { type });
    return new Promise((resolve, reject) => {
        api.saveDocument!(
            guid,
            fileName,
            {},
            blob,
            () => resolve(),
            e => reject(e ?? new Error("Upload failed"))
        );
    });
}

const CHUNK_BYTES = 192 * 1024;

/** Splits a file into base64 JSON chunks for the attribute + microflow fallback. */
export function fileChunks(bytes: Uint8Array, fileName: string): { count: number; payload: (i: number) => string } {
    const count = Math.max(1, Math.ceil(bytes.length / CHUNK_BYTES));
    return {
        count,
        payload: i => {
            const part = bytes.subarray(i * CHUNK_BYTES, (i + 1) * CHUNK_BYTES);
            let binary = "";
            for (let j = 0; j < part.length; j += 8192) {
                binary += String.fromCharCode.apply(null, Array.from(part.subarray(j, j + 8192)));
            }
            return JSON.stringify({
                fileName,
                chunkIndex: i,
                chunkCount: count,
                last: i === count - 1,
                base64: btoa(binary)
            });
        }
    };
}

export function downloadBytes(bytes: Uint8Array, fileName: string): void {
    const type = /\.csv$/i.test(fileName) ? "text/csv;charset=utf-8" : XLSX_MIME;
    const url = URL.createObjectURL(new Blob([bytes as BlobPart], { type }));
    const link = document.createElement("a");
    link.href = url;
    link.download = fileName;
    link.style.display = "none";
    document.body.appendChild(link);
    link.click();
    window.setTimeout(() => {
        document.body.removeChild(link);
        URL.revokeObjectURL(url);
    }, 0);
}
