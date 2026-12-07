// The undo record. An edit runs in place; every write to the document records how to take it
// back. A copy can then take an edit back without a copy of the document: when the edit throws
// midway, or to put the server's change before its own pending ones and apply them again.

import type { OrderedCounters, OrderedDocument, OrderedUndoStep } from './types.ts';

/** How to take back one edit's writes, last first. @public */
export interface OrderedUndoRecord {
  readonly steps: readonly OrderedUndoStep[];
}

/** An edit's result, and the record that takes the edit back. @public */
export interface OrderedUndoRecorded<T> {
  readonly value: T;
  readonly record: OrderedUndoRecord;
}

/** Each document's version: a new object after each write. */
const VERSIONS = new WeakMap<OrderedDocument, object>();

/**
 * The document's version: the same object until the document's next write, so what is kept by a
 * version (a cache) goes with it. This holds only while every write to the document or its side
 * state calls `recordUndo` (a take-back moves the version too). A write that does not, such as an
 * open's restore of saved side state, comes before the version's first read.
 */
export function documentVersion(doc: OrderedDocument): object {
  let version = VERSIONS.get(doc);
  if (version === undefined) {
    version = {};
    VERSIONS.set(doc, version);
  }

  return version;
}

/** Record how to take back one write, when an undo record is open. The document's version moves. */
export function recordUndo(doc: OrderedDocument, step: OrderedUndoStep): void {
  VERSIONS.delete(doc);
  doc.undo?.push(step);
}

/**
 * Run an edit inside an undo record. When the edit throws, its writes are taken back and the
 * error goes on. Records do not nest: one edit is one record.
 *
 * @public
 */
export function withUndoRecord<T>(doc: OrderedDocument, edit: () => T): OrderedUndoRecorded<T> {
  if (doc.undo !== null) throw new Error('An undo record is already open.');
  const counters: OrderedCounters = { ...doc.counters };
  const steps: OrderedUndoStep[] = [() => Object.assign(doc.counters, counters)];
  doc.undo = steps;
  let value: T;
  try {
    value = edit();
  } catch (error) {
    doc.undo = null;
    takeBack(doc, { steps });
    throw error;
  }

  doc.undo = null;
  return { value, record: { steps } };
}

/**
 * Take back an edit's writes, last first. The document must be in the state the edit left,
 * or in a state that later records were already taken back from.
 *
 * @public
 */
export function takeBack(doc: OrderedDocument, record: OrderedUndoRecord): void {
  if (doc.undo !== null) throw new Error('An undo record is open.');
  VERSIONS.delete(doc);
  for (let at = record.steps.length - 1; at >= 0; at -= 1) record.steps[at]?.();
}
