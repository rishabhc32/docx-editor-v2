// An object whose text box shows a pending suggestion (found by a host's full run: a party moved
// a text box that held another person's pending join). A move's copy takes the text box as it
// shows, and a new object's text box reads every revision in it as the object's suggestion, so
// the other person's change went into the mover's suggestion under the mover's name: a reject of
// it left the copy changed, an accept of the move first left it on no card, and today's check
// could not take the move back alone. The move is refused by name, as a move of words a
// suggestion holds is; once the suggestion is decided or taken back, the object moves. A party's
// deletion of the object wraps another person's insertion or deletion in the text box, and an
// accept of it takes theirs away undecided: nested, as today's check judges it. A pending format
// or paragraph press there passes, as a deletion of words under another person's format does.

import { describe, expect, test } from 'bun:test';
import { serializeOoxmlPart } from '../../../store/package/ooxml-tree.ts';
import { orderedCardSeen } from '../change/apply-decide.ts';
import { applyOrderedChange } from '../change/apply.ts';
import { openOrderedWordFile } from '../client/open.ts';
import { composeOrderedPart, orderedViewParagraph } from '../compose/compose.ts';
import { orderedPlaceAt } from '../edits/places.ts';
import { isTextBoxStoryName } from '../model/text-boxes.ts';
import type { OrderedDocument } from '../model/types.ts';
import { OrderedRoom } from '../room/room.ts';
import { suggestionsOnlyPolicy } from '../room/suggestions-only.ts';
import { at, BODY, DIRECT, EDIT, markOf } from './change-apply-fixture.ts';
import { checkEveryCard, checkFold, mediaStore } from './fold-check.ts';
import { actor } from './room-harness.ts';
import { bodyOf, docx, MATRIX_EXTRAS, MATRIX_ITEMS } from './word-fixtures.ts';

const BOX_ITEM = MATRIX_ITEMS.find((item) => item.key === 'textbox');
if (!BOX_ITEM) {
  throw new Error('no text box item');
}

/** "Before the item." / "Alpha ￼ Omega." (a text box saying "Box text") / "After the item." */
const FILE = docx(bodyOf(BOX_ITEM), MATRIX_EXTRAS);

const BOB = actor('Bob', 'bob-1', 'party');
const CY = actor('Cy', 'cy-1', 'party');
const OLGA = actor('Olga', 'olga-1', 'organiser');

function roomOn() {
  let tick = 0;
  const { document, base } = openOrderedWordFile(FILE, { file: 1 });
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
  const [box = ''] = [...room.document.stories.keys()].filter(isTextBoxStoryName);
  return { doc: room.document, base, send, box };
}

type Room = ReturnType<typeof roomOn>;

const inBox = ({ doc, box }: Room, index: number, n: number) => {
  const view = orderedViewParagraph(doc, box, index);
  if (!view) {
    throw new Error(`no paragraph ${index} in the text box`);
  }

  return orderedPlaceAt(view, n);
};

/** The object, "￼" in "Alpha ￼ Omega.", by `mode`. */
const objectOf = (doc: OrderedDocument, mode: typeof EDIT | typeof DIRECT = EDIT) =>
  ({ ...mode, from: at(doc, 1, 6), to: at(doc, 1, 7) }) as const;

/** The object's move to the start of "After the item.". */
const moveOf = (doc: OrderedDocument, mode: typeof EDIT | typeof DIRECT = EDIT) => ({
  kind: 'move',
  ...objectOf(doc, mode),
  place: at(doc, 2, 0),
});

/** Bob's pending change of each kind in the text box; the join's paragraphs come from Olga. */
const PENDING: Record<string, (room: Room) => void> = {
  typing: (r) =>
    r.send(BOB, {
      kind: 'insert',
      part: r.box,
      mode: 'suggest',
      place: inBox(r, 0, 3),
      text: ' new',
    }),
  deletion: (r) =>
    r.send(BOB, {
      kind: 'delete',
      part: r.box,
      mode: 'suggest',
      from: inBox(r, 0, 0),
      to: inBox(r, 0, 4),
    }),
  enter: (r) => r.send(BOB, { kind: 'split', part: r.box, mode: 'suggest', place: inBox(r, 0, 4) }),
  join: (r) => {
    r.send(OLGA, { kind: 'split', part: r.box, mode: 'edit', place: inBox(r, 0, 4) });
    r.send(BOB, { kind: 'join', part: r.box, mode: 'suggest', mark: markOf(r.doc, 0, r.box) });
  },
  format: (r) =>
    r.send(BOB, {
      kind: 'format',
      part: r.box,
      mode: 'suggest',
      from: inBox(r, 0, 0),
      to: inBox(r, 0, 3),
      properties: [{ localName: 'b' }],
    }),
  centred: (r) =>
    r.send(BOB, {
      kind: 'paragraph-property',
      part: r.box,
      mode: 'suggest',
      marks: [markOf(r.doc, 0, r.box)],
      properties: [{ localName: 'jc', attributes: { val: 'center' } }],
    }),
};

/** Bob's one suggestion, once it is made. */
const bobsOf = (doc: OrderedDocument) =>
  [...doc.suggestions.keys()].find((id) => id.includes('bob'));

const boxTexts = (doc: OrderedDocument) =>
  [...doc.stories.keys()].filter(isTextBoxStoryName).map((name) =>
    orderedViewParagraph(doc, name, 0)
      ?.chars.map((c) => c.ch)
      .join('')
  );

const body = (doc: OrderedDocument) => serializeOoxmlPart(composeOrderedPart(doc, BODY).part);

function decide(r: Room, suggestion: string, status: 'accepted' | 'rejected'): string {
  const seen = orderedCardSeen(r.doc, suggestion);
  return r.send(OLGA, { kind: 'decide', cards: [{ suggestions: seen }], status });
}

describe('an object whose text box shows a pending suggestion', () => {
  test('a move of it is refused by name for every person, whatever the change in the text box', () => {
    for (const [kind, make] of Object.entries(PENDING)) {
      const r = roomOn();
      make(r);
      const before = body(r.doc);
      for (const [who, mode] of [
        [CY, EDIT],
        [BOB, EDIT],
        [OLGA, DIRECT],
      ] as const) {
        expect([kind, who.person.name, r.send(who, moveOf(r.doc, mode))]).toEqual([
          kind,
          who.person.name,
          'apply-refused/move-of-suggestion',
        ]);
      }

      expect(body(r.doc)).toBe(before);
    }
  });

  test('a move applies once the suggestion is decided or taken back; the copy shows it as decided', async () => {
    for (const end of ['accepted', 'rejected', 'retracted'] as const) {
      const r = roomOn();
      PENDING.typing?.(r);
      const typed = bobsOf(r.doc) ?? '';
      if (end === 'retracted') {
        expect(r.send(BOB, { kind: 'retract', suggestions: [typed] })).toBe('accepted');
      } else {
        expect(decide(r, typed, end)).toBe('accepted');
      }

      const shown = end === 'accepted' ? 'Box new text' : 'Box text';
      const before = body(r.doc);
      expect(r.send(CY, moveOf(r.doc))).toBe('accepted');
      expect([end, boxTexts(r.doc)]).toEqual([end, [shown, shown]]);

      // The copy holds no change of its own in its text box, and every card decides both ways
      const boxes = body(r.doc).match(/<w:txbxContent>[\s\S]*?<\/w:txbxContent>/g) ?? [];
      expect(boxes.join()).not.toMatch(/<w:(ins|del) /);
      await checkFold(r.doc, r.base, mediaStore(r.base), `the move after ${end}`);
      expect(await checkEveryCard(r.doc, r.base, mediaStore(r.base), `move, ${end}`)).toBe(1);
      const [move = ''] = [...r.doc.suggestions.keys()].filter((id) => id.includes('cy'));
      expect(decide(r, move, 'rejected')).toBe('accepted');
      expect([end, body(r.doc)]).toEqual([end, before]);
    }
  });

  test("a party's deletion of it is nested over another person's insertion or deletion there", async () => {
    const expected: Record<string, string> = {
      typing: 'policy-nested/nested',
      deletion: 'policy-nested/nested',
      enter: 'policy-nested/nested',
      join: 'policy-nested/nested',
      format: 'accepted',
      centred: 'accepted',
    };
    for (const [kind, make] of Object.entries(PENDING)) {
      const r = roomOn();
      make(r);
      const verdict = r.send(CY, { kind: 'delete', ...objectOf(r.doc) });
      expect([kind, verdict]).toEqual([kind, expected[kind]]);
      if (verdict === 'accepted') {
        await checkFold(r.doc, r.base, mediaStore(r.base), `the deletion over ${kind}`);
        expect(await checkEveryCard(r.doc, r.base, mediaStore(r.base), kind)).toBe(2);
      }

      // The change's author and the organiser may delete it
      for (const [who, mode] of [
        [BOB, EDIT],
        [OLGA, DIRECT],
      ] as const) {
        const own = roomOn();
        make(own);
        expect([
          kind,
          who.person.name,
          own.send(who, { kind: 'delete', ...objectOf(own.doc, mode) }),
        ]).toEqual([kind, who.person.name, 'accepted']);
      }
    }
  });
});
