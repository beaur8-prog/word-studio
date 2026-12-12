/** In-process commands. Neither renderer objects nor plans are wire formats. */
export type EditError =
  | 'DOCUMENT_GONE' | 'READ_ONLY' | 'EDITOR_BUSY'
  | 'TARGET_CHANGED' | 'REVISION_CONFLICT' | 'INVALID_PLAN'
  | 'OVERLAPPING_EDITS' | 'UNSUPPORTED_OPERATION' | 'INVALID_ARGUMENT';

export type Result<T> =
  | { readonly ok: true; readonly value: T }
  | { readonly ok: false; readonly code: EditError };

export interface EditPlan<Change> {
  readonly changes: readonly Change[];
}

export interface Applied {
  readonly applied: boolean;
  readonly changedCount: number;
}

/** Plans are owned by the issuing API instance. A preview alone never authorizes a write. */
export interface EditCommands<Operation, Change> {
  plan(operations: readonly Operation[]): Result<EditPlan<Change>>;
  commit(plan: EditPlan<Change>): Result<Applied>;
}
