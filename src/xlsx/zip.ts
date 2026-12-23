/* eslint-disable no-bitwise, @typescript-eslint/prefer-for-of */
import { deflateSync, inflateSync, unzipSync, Unzipped } from "fflate";

/**
 * Minimal ZIP container using the browser's native deflate (CompressionStream), which is several
 * times faster than a JavaScript deflate for the tens of megabytes of XML inside a large workbook.
 * Falls back to fflate where the native streams are not available.
 */

export type Files = Unzipped;

const hasNative =
    typeof (globalThis as { CompressionStream?: unknown }).CompressionStream === "function" &&
    typeof (globalThis as { DecompressionStream?: unknown }).DecompressionStream === "function" &&
    typeof Blob === "function" &&
    typeof Response === "function";

// eslint-disable-next-line @typescript-eslint/no-explicit-any
async function pipe(data: Uint8Array, stream: TransformStream<any, Uint8Array>): Promise<Uint8Array> {
    const out = new Blob([data as BlobPart]).stream().pipeThrough(stream);
    return new Uint8Array(await new Response(out).arrayBuffer());
}

async function inflateRaw(data: Uint8Array): Promise<Uint8Array> {
    if (hasNative) {
        try {
            return await pipe(data, new DecompressionStream("deflate-raw" as CompressionFormat));
        } catch {
            // fall through to JS inflate
        }
    }
    return inflateSync(data);
}

async function deflateRaw(data: Uint8Array): Promise<Uint8Array> {
    if (hasNative) {
        try {
            return await pipe(data, new CompressionStream("deflate-raw" as CompressionFormat));
        } catch {
            // fall through to JS deflate
        }
    }
    return deflateSync(data, { level: 1 });
}

const CRC_TABLE = (() => {
    const t = new Int32Array(256);
    for (let n = 0; n < 256; n++) {
        let c = n;
        for (let k = 0; k < 8; k++) {
            c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
        }
        t[n] = c;
    }
    return t;
})();

export function crc32(data: Uint8Array): number {
    let crc = -1;
    for (let i = 0; i < data.length; i++) {
        crc = CRC_TABLE[(crc ^ data[i]) & 0xff] ^ (crc >>> 8);
    }
    return (crc ^ -1) >>> 0;
}

export async function unzip(bytes: Uint8Array): Promise<Files> {
    const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    // find the end-of-central-directory record
    let eocd = -1;
    for (let i = bytes.length - 22; i >= Math.max(0, bytes.length - 65557); i--) {
        if (view.getUint32(i, true) === 0x06054b50) {
            eocd = i;
            break;
        }
    }
    if (eocd < 0) {
        throw new Error("not a zip file");
    }
    const count = view.getUint16(eocd + 10, true);
    let p = view.getUint32(eocd + 16, true);
    if (count === 0xffff || p === 0xffffffff) {
        return unzipSync(bytes); // ZIP64: let fflate handle it
    }
    const decoder = new TextDecoder();
    const jobs: Array<Promise<[string, Uint8Array]>> = [];
    for (let i = 0; i < count; i++) {
        if (view.getUint32(p, true) !== 0x02014b50) {
            throw new Error("corrupt zip directory");
        }
        const method = view.getUint16(p + 10, true);
        const compSize = view.getUint32(p + 20, true);
        const size = view.getUint32(p + 24, true);
        const nameLen = view.getUint16(p + 28, true);
        const extraLen = view.getUint16(p + 30, true);
        const commentLen = view.getUint16(p + 32, true);
        const local = view.getUint32(p + 42, true);
        const name = decoder.decode(bytes.subarray(p + 46, p + 46 + nameLen));
        p += 46 + nameLen + extraLen + commentLen;
        if (compSize === 0xffffffff || size === 0xffffffff) {
            return unzipSync(bytes);
        }
        if (name.endsWith("/")) {
            continue;
        }
        const dataStart = local + 30 + view.getUint16(local + 26, true) + view.getUint16(local + 28, true);
        const data = bytes.subarray(dataStart, dataStart + compSize);
        if (method === 0) {
            jobs.push(Promise.resolve([name, data.slice()]));
        } else if (method === 8) {
            jobs.push(inflateRaw(data).then(out => [name, out]));
        } else {
            throw new Error(`unsupported zip compression method ${method}`);
        }
    }
    const files: Files = {};
    (await Promise.all(jobs)).forEach(([name, data]) => {
        files[name] = data as Files[string];
    });
    return files;
}

export async function zip(files: Files): Promise<Uint8Array> {
    const encoder = new TextEncoder();
    const names = Object.keys(files);
    // [Content_Types].xml first, as Excel itself does
    names.sort((a, b) => (a === "[Content_Types].xml" ? -1 : b === "[Content_Types].xml" ? 1 : 0));
    const entries = await Promise.all(
        names.map(async name => {
            const data = files[name];
            const compressed = data.length > 64 ? await deflateRaw(data) : data;
            const method = compressed === data ? 0 : 8;
            return { name: encoder.encode(name), data, compressed, method, crc: crc32(data) };
        })
    );

    let total = 22;
    entries.forEach(e => {
        total += 30 + e.name.length + e.compressed.length + 46 + e.name.length;
    });
    const out = new Uint8Array(total);
    const view = new DataView(out.buffer);
    let p = 0;
    const offsets: number[] = [];
    // DOS date/time: 2026-01-01 00:00
    const dosTime = 0;
    const dosDate = ((2026 - 1980) << 9) | (1 << 5) | 1;

    entries.forEach(e => {
        offsets.push(p);
        view.setUint32(p, 0x04034b50, true);
        view.setUint16(p + 4, 20, true);
        view.setUint16(p + 6, 0x0800, true); // UTF-8 names
        view.setUint16(p + 8, e.method, true);
        view.setUint16(p + 10, dosTime, true);
        view.setUint16(p + 12, dosDate, true);
        view.setUint32(p + 14, e.crc, true);
        view.setUint32(p + 18, e.compressed.length, true);
        view.setUint32(p + 22, e.data.length, true);
        view.setUint16(p + 26, e.name.length, true);
        view.setUint16(p + 28, 0, true);
        out.set(e.name, p + 30);
        out.set(e.compressed, p + 30 + e.name.length);
        p += 30 + e.name.length + e.compressed.length;
    });
    const dirStart = p;
    entries.forEach((e, i) => {
        view.setUint32(p, 0x02014b50, true);
        view.setUint16(p + 4, 20, true);
        view.setUint16(p + 6, 20, true);
        view.setUint16(p + 8, 0x0800, true);
        view.setUint16(p + 10, e.method, true);
        view.setUint16(p + 12, dosTime, true);
        view.setUint16(p + 14, dosDate, true);
        view.setUint32(p + 16, e.crc, true);
        view.setUint32(p + 20, e.compressed.length, true);
        view.setUint32(p + 24, e.data.length, true);
        view.setUint16(p + 28, e.name.length, true);
        view.setUint16(p + 30, 0, true);
        view.setUint16(p + 32, 0, true);
        view.setUint16(p + 34, 0, true);
        view.setUint16(p + 36, 0, true);
        view.setUint32(p + 38, 0, true);
        view.setUint32(p + 42, offsets[i], true);
        out.set(e.name, p + 46);
        p += 46 + e.name.length;
    });
    view.setUint32(p, 0x06054b50, true);
    view.setUint16(p + 4, 0, true);
    view.setUint16(p + 6, 0, true);
    view.setUint16(p + 8, entries.length, true);
    view.setUint16(p + 10, entries.length, true);
    view.setUint32(p + 12, p - dirStart, true);
    view.setUint32(p + 16, dirStart, true);
    view.setUint16(p + 20, 0, true);
    return out;
}
