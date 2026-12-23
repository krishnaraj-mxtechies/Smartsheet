/** Unit tests for the MX SmartSheet engine (pure TypeScript, no DOM rendering). */
module.exports = {
    testEnvironment: "node",
    rootDir: ".",
    testMatch: ["<rootDir>/src/**/__tests__/**/*.spec.ts"], testTimeout: 60000,
    transform: {
        "^.+\\.tsx?$": [
            "ts-jest",
            {
                tsconfig: {
                    jsx: "react-jsx",
                    esModuleInterop: true,
                    module: "commonjs",
                    target: "es2019",
                    types: ["jest"],
                    noEmit: false,
                    sourceMap: false,
                    isolatedModules: true
                },
                diagnostics: false
            }
        ]
    },
    moduleNameMapper: {
        "\\.(css|scss)$": "<rootDir>/src/engine/__tests__/styleStub.js"
    }
};
