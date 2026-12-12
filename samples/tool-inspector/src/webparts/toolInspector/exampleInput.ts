import type { ToolInputSchema } from 'spfx-webmcp';

interface PropertySchema {
  readonly type?: string;
  readonly enum?: readonly unknown[];
  readonly minimum?: number;
}

function exampleValue({ type, enum: choices, minimum }: PropertySchema): unknown {
  if (choices && choices.length > 0) {
    return choices[0];
  }
  switch (type) {
    case 'integer':
    case 'number':
      return minimum ?? 0;
    case 'boolean':
      return false;
    case 'array':
      return [];
    case 'object':
      return {};
    default:
      return '';
  }
}

/** Starting JSON for a tool: its required properties, for the developer to fill in. */
export function createExampleInput(schema: ToolInputSchema): string {
  const entries = (schema.required ?? []).map((name) => [
    name,
    exampleValue((schema.properties?.[name] ?? {}) as PropertySchema)
  ]);
  return JSON.stringify(Object.fromEntries(entries), undefined, 2);
}
