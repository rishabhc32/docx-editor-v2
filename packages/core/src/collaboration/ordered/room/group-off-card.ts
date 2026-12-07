// Revisions the engine decides as one group: a table's, a row's or a cell's insertion or deletion
// and what the container holds (`planRevisionBatch` joins every change inside the container to
// it), and a revision and the one around it (`holdersOf`). The organiser decides one card at a
// time. A change that puts another person's suggestion in such a group with its own, when no card
// holds both, leaves both cards undecidable (`incomplete-group`), in the editor alone too.

import { CardRead, heldIn, holdersOf, orderedCardOf } from '../card-of.ts';
import type { OrderedChangeOutcome } from '../change/apply.ts';
import { isHidden, madeBy, pendingByOther, storyOfItem } from '../model/document.ts';
import type { OrderedMaker } from '../model/person.ts';
import type { OrderedDocument, OrderedItem } from '../model/types.ts';

const TABLE_CONTAINERS: ReadonlySet<string> = new Set(['tbl', 'tr', 'tc']);

/** Whether an item is a table's, a row's or a cell's own open or close item. */
const isTableEdge = (item: OrderedItem): boolean =>
  (item.kind === 'open' || item.kind === 'close') &&
  item.token !== undefined &&
  TABLE_CONTAINERS.has(item.token);

/** The suggestions that inserted or struck a container around an item, or the item's own. */
function containersOf(item: OrderedItem): string[] {
  const ids = [...item.within.by, ...item.within.dels];
  if (isTableEdge(item)) {
    if (item.by !== null) {
      ids.push(item.by);
    }

    ids.push(...item.dels);
  }

  return ids;
}

/** The suggestions that mark an item in the Word file: its insertion, deletions and records. */
function marksOf(item: OrderedItem): string[] {
  const ids = item.by === null ? [...item.dels] : [item.by, ...item.dels];
  for (const record of [...item.fmts, ...item.props]) {
    // A record shown with no change record of its own writes nothing Word could decide
    if (!('untracked' in record && record.untracked === true)) {
      ids.push(record.suggestion);
    }
  }

  return ids;
}

/** Whether a suggestion inserted or struck a table, a row or a cell, kept in `known`. */
function changesTable(doc: OrderedDocument, id: string, known: Map<string, boolean>): boolean {
  let found = known.get(id);
  if (found === undefined) {
    found = false;
    for (const item of doc.labelled.get(id) ?? []) {
      if (isTableEdge(item) && (item.by === id || item.dels.includes(id))) {
        found = true;
        break;
      }
    }

    known.set(id, found);
  }

  return found;
}

/**
 * Another person's pending suggestion that a decision of the change would take with it, though
 * no card holds both, or null: their change in a table, a row or a cell the change's suggestion
 * inserted or struck, or the change's record or words in a table, a row or a cell theirs inserted
 * or struck; their revision around the change's or inside it (`holdersOf`, `heldIn`), such as
 * their words in the text box of an object the change struck. A change the card holds with it,
 * such as a paragraph change in their new row (join 1), is decided with it.
 */
export function groupOffCard(
  doc: OrderedDocument,
  maker: OrderedMaker,
  outcome: OrderedChangeOutcome
): string | null {
  const read = new CardRead(doc);
  const known = new Map<string, boolean>();
  const changesTableOf = (id: string) => changesTable(doc, id, known);
  for (const id of outcome.suggestions) {
    if (!madeBy(doc, id, maker)) {
      continue;
    }

    const tied = new Set<string>();
    for (const item of doc.labelled.get(id) ?? []) {
      if (isHidden(doc, item)) {
        continue;
      }

      const story = storyOfItem(doc, item);
      const object = story === null ? null : read.objectOf(story);
      for (const other of [
        ...holdersOf(read, item, id, object),
        ...heldIn(read, item, id, object),
      ]) {
        if (pendingByOther(doc, other, maker)) {
          tied.add(other);
        }
      }

      const containers = containersOf(item);
      if (containers.length === 0) {
        continue;
      }

      const marks = marksOf(item);
      let others: string[] = [];
      if (containers.includes(id) && changesTableOf(id)) {
        // Anything of theirs in the party's new or struck table, row or cell
        others = [...marks, ...containers];
      } else if (marks.includes(id)) {
        // The party's mark in their new or struck table, row or cell
        others = containers.filter(changesTableOf);
      }

      for (const other of others) {
        if (pendingByOther(doc, other, maker)) {
          tied.add(other);
        }
      }
    }

    if (tied.size > 0) {
      const card = orderedCardOf(doc, id)?.suggestions ?? [];
      const off = [...tied].find((other) => !card.includes(other));
      if (off !== undefined) {
        return off;
      }
    }
  }

  return null;
}
