// A room's cards against the Word file it writes, read as the editor alone reads it: the review
// items over more than one card, and why the engine's plan skips any revision of a card decided
// alone.

import { readOoxmlPackage } from '../../../store/package/ooxml-package.ts';
import type { OoxmlPart } from '../../../store/package/ooxml-tree.ts';
import { reviewItemKey } from '../../../store/store/review-items.ts';
import { revisionItemsOf } from '../../../store/store/review-reads.ts';
import { planRevisionBatch } from '../../../store/store/revision-batch.ts';
import { revisionKey } from '../../../store/store/tree-op-tracked-adjacency.ts';
import { orderedCards } from '../decide.ts';
import { revisionIdsOf } from '../model/revision-ids.ts';
import type { OrderedDocument } from '../model/types.ts';

function documentPart(file: Uint8Array): OoxmlPart {
  const read = readOoxmlPackage(file);
  if (!read.ok) {
    throw new Error(read.reason);
  }

  const part = read.package.parts.get('/word/document.xml');
  if (!part || !('root' in part)) {
    throw new Error('no document part');
  }

  return part;
}

/** Each card's id, by the `w:id`, author and date of its suggestions' revisions. */
function cardByMark(doc: OrderedDocument): Map<string, string> {
  const out = new Map<string, string>();
  for (const card of orderedCards(doc)) {
    for (const id of card.suggestions) {
      const { author, date } = doc.suggestions.get(id)?.attribution ?? { author: '' };
      for (const mark of revisionIdsOf(doc, id)) {
        out.set(revisionKey(mark, author, date), card.id);
      }
    }
  }

  return out;
}

/** The editor alone's review items whose revisions are on more than one of the room's cards. */
export function itemsOverCards(doc: OrderedDocument, file: Uint8Array): string[] {
  const cards = cardByMark(doc);
  return revisionItemsOf(documentPart(file))
    .filter(
      (item) =>
        new Set(item.addresses.map((a) => cards.get(revisionKey(a.id, a.author, a.date)))).size > 1
    )
    .map((item) => `${item.revisionKind} ${item.text}`);
}

/**
 * Why the engine's plan skips any of each card's revisions decided alone, accept and reject, in
 * the Word file the room writes: each card's revisions found by their `w:id`s.
 */
export function cardSkips(doc: OrderedDocument, file: Uint8Array): string[] {
  const part = documentPart(file);
  const items = revisionItemsOf(part);
  const cards = cardByMark(doc);
  const reasons = new Set<string>();
  for (const card of orderedCards(doc)) {
    const keys = items
      .filter((item) =>
        item.addresses.some((a) => cards.get(revisionKey(a.id, a.author, a.date)) === card.id)
      )
      .map(reviewItemKey);
    for (const action of ['accept', 'reject'] as const) {
      for (const skip of planRevisionBatch(part, action, keys).result.skipped) {
        reasons.add(`${card.id} ${action} ${skip.reason}`);
      }
    }
  }

  return [...reasons];
}
