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

export default args => {
    const configs = args.configDefaultConfig;
    return configs.map(config => {
        const original = config.onwarn;
        const next = { ...config };
        LEGACY_INPUT_KEYS.forEach(key => delete next[key]);
        if (next.output) {
            next.output = Array.isArray(next.output) ? next.output.map(cleanOutput) : cleanOutput(next.output);
        }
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
