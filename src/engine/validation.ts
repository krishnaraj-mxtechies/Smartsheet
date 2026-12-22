import { z } from "zod";
import type { ColumnKind, MxValue } from "./types";

export interface ValidationRules {
    title: string;
    kind: ColumnKind;
    required: boolean;
    min?: string;
    max?: string;
    pattern?: string;
    message?: string;
}

function toNumber(text: string | undefined): number | undefined {
    if (text === undefined || text.trim() === "") {
        return undefined;
    }
    const n = Number(text.trim());
    return Number.isFinite(n) ? n : undefined;
}

function compileRegex(pattern: string | undefined): RegExp | undefined {
    if (!pattern) {
        return undefined;
    }
    try {
        return new RegExp(pattern);
    } catch {
        console.warn(`MX SmartSheet: ignoring invalid pattern ${pattern}`);
        return undefined;
    }
}

/**
 * Builds a Zod schema for a column from its Studio Pro configuration, and returns a validator
 * that produces a single human-readable message (or undefined when valid).
 */
export function createValidator(rules: ValidationRules): (value: MxValue) => string | undefined {
    const min = toNumber(rules.min);
    const max = toNumber(rules.max);
    const regex = compileRegex(rules.pattern);
    const label = rules.title || "Value";

    let schema: z.ZodType;
    switch (rules.kind) {
        case "number": {
            let num = z.number({ invalid_type_error: `${label} must be a number` });
            if (min !== undefined) {
                num = num.min(min, { message: `${label} must be at least ${min}` });
            }
            if (max !== undefined) {
                num = num.max(max, { message: `${label} must be at most ${max}` });
            }
            schema = num;
            break;
        }
        case "text": {
            let str = z.string();
            if (min !== undefined) {
                str = str.min(min, { message: `${label} must have at least ${min} characters` });
            }
            if (max !== undefined) {
                str = str.max(max, { message: `${label} must have at most ${max} characters` });
            }
            if (regex) {
                str = str.regex(regex, { message: `${label} has an invalid format` });
            }
            schema = rules.required ? str.refine(s => s.trim().length > 0, { message: `${label} is required` }) : str;
            break;
        }
        case "date":
            schema = z
                .date({ invalid_type_error: `${label} must be a valid date` })
                .refine(d => !Number.isNaN(d.getTime()), {
                    message: `${label} must be a valid date`
                });
            break;
        case "boolean":
            schema = z.boolean();
            break;
        default:
            schema = z.string();
    }

    return (value: MxValue): string | undefined => {
        const empty = value === undefined || value === null || (typeof value === "string" && value === "");
        if (empty) {
            return rules.required && rules.kind !== "boolean" ? rules.message || `${label} is required` : undefined;
        }
        const candidate = rules.kind === "number" ? Number(String(value)) : value;
        const result = schema.safeParse(candidate);
        if (result.success) {
            return undefined;
        }
        return rules.message || result.error.issues[0]?.message || `${label} is invalid`;
    };
}
