import { build } from "esbuild";
import { readFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { fileURLToPath } from "node:url";

/**
 * Extends the default Mendix pluggable widget build (picked up automatically by pluggable-widgets-tools).
 *
 * 1. Glide Data Grid and Zod ship `#__PURE__` annotations in positions Rollup cannot use. Rollup only
 *    drops those comments (INVALID_ANNOTATION), but the Mendix build treats every warning as fatal,
 *    so that single warning is ignored for files under node_modules. All other warnings still fail.
 * 2. When a custom config is loaded, Rollup re-validates the default options. Some legacy keys in the
 *    default config are then rejected, and `inlineDynamicImports` must live in `output`. The widget
 *    must be a single file, so dynamic imports (used inside Glide Data Grid) are inlined.
 */
const LEGACY_INPUT_KEYS = [
    "acorn",
    "acornInjectPlugins",
    "maxParallelFileReads",
    "manualChunks",
    "preserveModules",
    "inlineDynamicImports"
];
const LEGACY_OUTPUT_KEYS = [
    "dynamicImportFunction",
    "experimentalDeepDynamicChunkOptimization",
    "namespaceToStringTag",
    "preferConst"
];

function cleanOutput(output) {
    const next = { ...output, inlineDynamicImports: true };
    LEGACY_OUTPUT_KEYS.forEach(key => delete next[key]);
    if (next.manualChunks === undefined) {
        delete next.manualChunks;
    }
    if (next.preserveModules) {
        delete next.inlineDynamicImports;
    }
    return next;
}

/**
 * 3. `import workerSource from "virtual:sheet-worker"` returns the Web Worker bundled by esbuild as
 *    a string, so the widget can start it from a blob URL and still ship as a single file.
 */
function sheetWorkerPlugin(production) {
    const id = "\0virtual:sheet-worker";
    return {
        name: "mx-smartsheet-worker",
        resolveId(source) {
            return source === "virtual:sheet-worker" ? id : null;
        },
        async load(source) {
            if (source !== id) {
                return null;
            }
            const entry = join(dirname(fileURLToPath(import.meta.url)), "src", "worker", "sheet.worker.ts");
            const result = await build({
                entryPoints: [entry],
                bundle: true,
                write: false,
                format: "iife",
                platform: "browser",
                target: "es2019",
                minify: production,
                legalComments: "none",
                metafile: true
            });
            Object.keys(result.metafile.inputs).forEach(file => this.addWatchFile(file));
            return `export default ${JSON.stringify(result.outputFiles[0].text)};`;
        }
    };
}

/**
 * 4. The spelling dictionary (Hunspell en-US from dictionary-en) is shipped next to the widget as
 *    assets/en.aff and assets/en.dic and loaded only when the user runs Spelling.
 */
function dictionaryAssetsPlugin() {
    const root = dirname(fileURLToPath(import.meta.url));
    return {
        name: "mx-smartsheet-dictionary",
        generateBundle(options) {
            const out = (options.file || options.dir || "").replace(/\\/g, "/");
            if (!/smartsheet\/SmartSheet\.m?js$/.test(out)) {
                return;
            }
            const dir = join(root, "node_modules", "dictionary-en");
            [
                ["index.aff", "assets/en.aff"],
                ["index.dic", "assets/en.dic"],
                ["license", "assets/dictionary-en.license.txt"]
            ].forEach(([from, to]) => {
                this.emitFile({ type: "asset", fileName: to, source: readFileSync(join(dir, from)) });
            });
        }
    };
}

export default args => {
    const configs = args.configDefaultConfig;
    return configs.map(config => {
        const original = config.onwarn;
        const next = { ...config };
        LEGACY_INPUT_KEYS.forEach(key => delete next[key]);
        if (next.output) {
            next.output = Array.isArray(next.output) ? next.output.map(cleanOutput) : cleanOutput(next.output);
        }
        next.plugins = [sheetWorkerPlugin(Boolean(args.configProduction)), ...(next.plugins || []), dictionaryAssetsPlugin()];
        next.onwarn = (warning, warn) => {
            const id = warning.id || warning.loc?.file || "";
            if (warning.code === "INVALID_ANNOTATION" && /node_modules/.test(id)) {
                return;
            }
            // Rollup's own normalisation re-adds legacy defaults; it only warns about them, so log them.
            if (warning.code === "UNKNOWN_OPTION") {
                return;
            }
            return original ? original(warning, warn) : warn(warning);
        };
        return next;
    });
};
