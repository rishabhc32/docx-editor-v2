// A party's move of words that end where another person's pending move begins. The range
// reaches the other move's range start, a marker with no width; the move strikes only the words
// it moves, so it takes nothing of the other move and nests in nothing: Word writes the two
// moves' ranges side by side, and today's check takes the party's move back alone. Before, the
// room read the marker as the other person's inserted content and refused the move as nested.

import { describe, expect, test } from 'bun:test';
import { orderedCardSeen } from '../change/apply-decide.ts';
import { applyOrderedChange } from '../change/apply.ts';
import { openOrderedWordFile } from '../client/open.ts';
import type { OrderedDocument } from '../model/types.ts';
import { OrderedRoom } from '../room/room.ts';
import { suggestionsOnlyPolicy } from '../room/suggestions-only.ts';
import { APPLY_FILE, at, EDIT, partsOf } from './change-apply-fixture.ts';
import { checkEveryCard, checkFold, mediaStore } from './fold-check.ts';
import { actor } from './room-harness.ts';

const BOB = actor('Bob', 'bob-1', 'party');
const CY = actor('Cy', 'cy-1', 'party');
const OLGA = actor('Olga', 'olga-1', 'organiser');

function roomOn() {
  let tick = 0;
  const { document, base } = openOrderedWordFile(APPLY_FILE, { file: 1 });
  const room = new OrderedRoom({
    document,
    applyChange: (doc, change, ctx) => void applyOrderedChange(doc, change, ctx),
    policy: suggestionsOnlyPolicy(),
    now: () => Date.UTC(2026, 9, 30) + 1000 * tick++,
  });
  let n = 0;
  const send = (who: typeof CY, change: object) => {
    const result = room.submit(who, [{ v: 1, id: `${who.namespace}:${++n}`, ...change } as never]);
    const refusal = result.refused[0];
    return refusal ? `${refusal.code}${refusal.reason ? `/${refusal.reason}` : ''}` : 'accepted';
  };
  return { doc: room.document, base, send };
}

/** The labels of every item a person's suggestions name. */
const labelsOf = (doc: OrderedDocument, who: string) =>
  [...doc.suggestions.keys()]
    .filter((id) => id.includes(who))
    .flatMap((id) => [...(doc.labelled.get(id) ?? [])])
    .map((item) => `${item.space}@${item.offset} by ${item.by} dels ${item.dels.join()}`)
    .sort();

describe("a move of words that end where another person's pending move begins", () => {
  // Bob moves "fee" (0, 4 to 7) to "Due in 30 days." (8, 4); Cy moves the words before either
  // half to "Signed here."
  for (const [where, line] of [
    ['its source', 0],
    ['its destination', 8],
  ] as const) {
    test(`at ${where}: accepted, Bob's move untouched, every card decides both ways`, async () => {
      const r = roomOn();
      expect(
        r.send(BOB, {
          kind: 'move',
          ...EDIT,
          from: at(r.doc, 0, 4),
          to: at(r.doc, 0, 7),
          place: at(r.doc, 8, 4),
        })
      ).toBe('accepted');
      const bob = labelsOf(r.doc, 'bob');
      expect(
        r.send(CY, {
          kind: 'move',
          ...EDIT,
          from: at(r.doc, line, 0),
          to: at(r.doc, line, 4),
          place: at(r.doc, 9, 0),
        })
      ).toBe('accepted');
      expect(labelsOf(r.doc, 'bob')).toEqual(bob);
      await checkFold(r.doc, r.base, mediaStore(r.base), where);
      expect(await checkEveryCard(r.doc, r.base, mediaStore(r.base), where)).toBe(2);

      // Each decision order gives the same file
      const ends: string[][] = [];
      for (const order of [
        ['bob', 'cy'],
        ['cy', 'bob'],
      ]) {
        const o = roomOn();
        o.send(BOB, {
          kind: 'move',
          ...EDIT,
          from: at(o.doc, 0, 4),
          to: at(o.doc, 0, 7),
          place: at(o.doc, 8, 4),
        });
        o.send(CY, {
          kind: 'move',
          ...EDIT,
          from: at(o.doc, line, 0),
          to: at(o.doc, line, 4),
          place: at(o.doc, 9, 0),
        });
        for (const who of order) {
          const id = [...o.doc.suggestions.keys()].find((s) => s.includes(who)) ?? '';
          const seen = orderedCardSeen(o.doc, id);
          expect(
            o.send(OLGA, { kind: 'decide', cards: [{ suggestions: seen }], status: 'rejected' })
          ).toBe('accepted');
        }

        ends.push(partsOf(o.doc));
      }

      expect(ends[0]).toEqual(ends[1]);
    });
  }
});
