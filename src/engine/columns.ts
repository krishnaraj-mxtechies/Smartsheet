import type { ListAttributeValue } from "mendix";
import type { ColumnsType } from "../../typings/SmartSheetProps";
import type { EnumOption, SheetColumn } from "./types";
import { createValidator } from "./validation";
import { isWritableType, kindOf } from "./valueCodec";

function enumOptions(attribute: ListAttributeValue): EnumOption[] {
    if (attribute.type !== "Enum" && attribute.type !== "Boolean") {
        return [];
    }
    const universe = (attribute.universe ?? []) as Array<string | boolean>;
    return universe
        .filter((v): v is string => typeof v === "string")
        .map(value => {
            let caption = value;
            try {
                caption = (attribute.formatter as { format: (v: unknown) => string }).format(value) || value;
            } catch {
                // keep key as caption
            }
            return { value, caption };
        });
}

export function buildColumns(configs: ColumnsType[]): SheetColumn[] {
    return configs.map((config, index) => {
        const attribute = config.attribute as ListAttributeValue;
        const kind = kindOf(attribute);
        const title = config.header?.value || `Column ${index + 1}`;
        return {
            index,
            id: `col-${index}`,
            title,
            width: Math.max(40, config.width || 160),
            kind,
            attribute,
            editable: config.editable && isWritableType(attribute),
            sortable: attribute.sortable,
            filterable: attribute.filterable,
            options: enumOptions(attribute),
            validate: createValidator({
                title,
                kind,
                required: config.required,
                min: config.minValue,
                max: config.maxValue,
                pattern: config.pattern,
                message: config.validationMessage?.value
            })
        };
    });
}

export function buildKeyColumn(attribute: ListAttributeValue | undefined, caption: string): SheetColumn | undefined {
    if (!attribute) {
        return undefined;
    }
    const kind = kindOf(attribute);
    return {
        index: -1,
        id: "key",
        title: caption || "Key",
        width: 140,
        kind,
        attribute,
        editable: false,
        sortable: attribute.sortable,
        filterable: attribute.filterable,
        options: [],
        validate: () => undefined
    };
}
