// Types describing the capability manifest — the machine-readable catalogue of
// every authoring operation the editor must expose. See `generate.mjs` for how
// it is derived and `test/editor-capability-coverage.test.ts` for the guarantee
// that it stays exhaustive.

/** What a capability operates on. Drives which selection makes it applicable. */
export type Operand = 'presentation' | 'slide' | 'shape' | 'cell';

/** What kind of value a parameter takes. */
export type ParamKind =
  | 'string'
  | 'number'
  | 'emu'
  | 'color'
  | 'boolean'
  | 'enum'
  | 'index'
  | 'object'
  | 'array';

export interface ParamSpec {
  readonly name: string;
  /** The raw TypeScript type text, for docs. */
  readonly type: string;
  readonly kind: ParamKind;
  readonly optional: boolean;
  readonly default?: string;
  readonly enumValues?: readonly string[];
}

/** Coarse grouping of what a capability acts on. */
export type CategoryId =
  | 'slide'
  | 'shape'
  | 'text'
  | 'paragraph'
  | 'fill'
  | 'stroke'
  | 'effect'
  | 'image'
  | 'table'
  | 'chart'
  | 'animation'
  | 'transition'
  | 'comment'
  | 'notes'
  | 'hyperlink'
  | 'slide-background'
  | 'section'
  | 'theme'
  | 'presentation'
  | 'misc';

export interface Capability {
  /** Matches the exported function name in `@office-kit/pptx` exactly. */
  readonly id: string;
  readonly operand: Operand;
  /** True when the library function's first argument is the operand object
   *  (the common case). False for factories like `createPresentation(options)`
   *  whose first argument is a real user parameter, not the operand. */
  readonly takesOperand: boolean;
  readonly category: CategoryId;
  /** Source file the function is declared in (for docs / traceability). */
  readonly file: string;
  readonly returns: string;
  readonly params: readonly ParamSpec[];
}

/** A capability with the name of its edit. */
export interface ResolvedCapability extends Capability {
  readonly label: string;
}
