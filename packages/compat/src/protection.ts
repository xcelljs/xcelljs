import type { ProtectOptions } from '@xcelljs/core';

/**
 * How to protect a sheet, as ExcelJS takes it: its README's own table,
 * plus `objects` and `scenarios` — the core's `editObjects` and
 * `editScenarios` under ExcelJS's names, which its writer reads out of
 * the model `protect` builds (4.4.0 measured, 2026-12-07).
 */
export type CompatProtectOptions = Omit<
  ProtectOptions,
  'password' | 'editObjects' | 'editScenarios' | 'recordedPassword'
> & {
  /** Whether shapes may still be edited (`objects="1"` locks them). */
  readonly objects?: boolean;
  /** Whether scenarios may still be edited (`scenarios="1"` locks them). */
  readonly scenarios?: boolean;
};
