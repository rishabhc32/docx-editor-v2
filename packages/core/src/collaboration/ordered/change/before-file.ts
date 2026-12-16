// A change made before a room's file (design D14). The room refuses it by name (`other-file`), and
// a client that follows the room to its next file drops it before it sends: one rule for both.

import { mintedChange, parseOrderedChangeId } from './ids.ts';
import type { OrderedChange } from './types.ts';

/** The earlier changes a change undoes: a revert's direct edits, a take-back's own edits. */
function undoneBy(change: OrderedChange): readonly string[] {
  if (change.kind === 'revert') {
    return change.suggestions.flatMap((id) => mintedChange(id, 'S') ?? []);
  }

  if (change.kind === 'retract') {
    return change.undo ?? [];
  }

  return [];
}

/** The namespace of a change made before a room's file, and the counter the file holds for it. */
export interface OrderedMadeBeforeFile {
  readonly namespace: string;
  readonly saved: number;
}

/**
 * Whether `change`, or a change it undoes, was made before a room's file: its counter is at or
 * under the one `counters` (the file's `lastCounters`) hold for its namespace. An editor that
 * opens the file has no undo of such an edit. Null when neither was.
 */
export function orderedMadeBeforeFile(
  change: OrderedChange,
  counters: ReadonlyMap<string, number>
): OrderedMadeBeforeFile | null {
  for (const made of [change.id, ...undoneBy(change)]) {
    const parsed = parseOrderedChangeId(made);
    const saved = parsed === null ? undefined : counters.get(parsed.namespace);
    if (parsed !== null && saved !== undefined && parsed.counter <= saved) {
      return { namespace: parsed.namespace, saved };
    }
  }

  return null;
}
