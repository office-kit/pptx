import type { GeneratedTools, JsonSchema } from '../core/agent-tools.ts';

interface CompactTools extends GeneratedTools {
  /** The definitions that several tools use, by `$defs` name. */
  readonly shared: Readonly<Record<string, JsonSchema>>;
}

/**
 * Makes every schema self-contained again. In the generated file a schema's
 * `$defs` is a list: a definition in `shared` by its name alone, any other as
 * a `[name, definition]` pair.
 */
export function expandTools({ shared, tools, ...rest }: CompactTools): GeneratedTools {
  const expand = <T extends JsonSchema>(schema: T): T => {
    if (!schema.$defs) return schema;
    const listed = schema.$defs as readonly (string | readonly [string, JsonSchema])[];
    const $defs = Object.fromEntries(
      listed.map((entry) => (typeof entry === 'string' ? [entry, shared[entry]!] : entry)),
    );
    return { ...schema, $defs };
  };
  return {
    ...rest,
    tools: tools.map((tool) => ({
      ...tool,
      input_schema: expand(tool.input_schema),
      output: expand(tool.output),
    })),
  };
}
