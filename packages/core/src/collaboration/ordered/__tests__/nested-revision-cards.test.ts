// A revision inside another one in the Word file: the engine's plan decides the two as one group
// (`planRevisionBatch` joins a revision to the one around it, except a format or property record
// inside a text insertion or deletion). A text box's content is inside its object's run, so its
// revisions are inside the object's `w:ins`, `w:del`, `w:moveFrom` or `w:moveTo`, and a record on
// moved words is inside their `w:moveFrom`. Where one person made both, they are one card (join
// 5), so the organiser decides them together in the room and in the editor alone. Where two
// people did, the change that ties them on no card is refused, the organiser's suggestion too.

import { describe, expect, test } from 'bun:test';
import { applyOrderedChange } from '../change/apply.ts';
import { openOrderedWordFile } from '../client/open.ts';
import { orderedViewParagraph } from '../compose/compose.ts';
import { orderedPackageBytes } from '../compose/package.ts';
import { orderedCards } from '../decide.ts';
import { orderedPlaceAt } from '../edits/places.ts';
import { isTextBoxStoryName } from '../model/text-boxes.ts';
import type { OrderedDocument } from '../model/types.ts';
import { OrderedRoom } from '../room/room.ts';
import { suggestionsOnlyPolicy } from '../room/suggestions-only.ts';
import { cardSkips } from './card-plan.ts';
import { addressOf, at, EDIT, markOf, opens } from './change-apply-fixture.ts';
import { checkEveryCard, checkFold, mediaStore } from './fold-check.ts';
import { actor } from './room-harness.ts';
import { bodyOf, docx, MATRIX_EXTRAS, MATRIX_ITEMS } from './word-fixtures.ts';

const BOX_ITEM = MATRIX_ITEMS.find((item) => item.key === 'textbox');
const TABLE_ITEM = MATRIX_ITEMS.find((item) => item.key === 'table');
if (!BOX_ITEM || !TABLE_ITEM) {
  throw new Error('no text box or table item');
}

/** "Before the item." / "Alpha ￼ Omega." (a text box saying "Box text") / "After the item." */
const FILE = docx(bodyOf(BOX_ITEM), MATRIX_EXTRAS);
/** "Before the item." / a table, its first cell "Alpha middle Omega." / "After the item." */
const TABLE_FILE = docx(bodyOf(TABLE_ITEM), MATRIX_EXTRAS);

const BOB = actor('Bob', 'bob-1', 'party');
const CY = actor('Cy', 'cy-1', 'party');
const OLGA = actor('Olga', 'olga-1', 'organiser');
type Actor = typeof CY;

function roomOn(file: Uint8Array, n = 1) {
  let tick = 0;
  const { document, base } = openOrderedWordFile(file, { file: n });
  const room = new OrderedRoom({
    document,
    applyChange: (doc, change, ctx) => void applyOrderedChange(doc, change, ctx),
    policy: suggestionsOnlyPolicy(),
    now: () => Date.UTC(2026, 9, 30) + 1000 * tick++,
  });
  let count = 0;
  const send = (who: Actor, change: object) => {
    const id = `${who.namespace}:${++count}`;
    const refusal = room.submit(who, [{ v: 1, id, ...change } as never]).refused[0];
    return refusal ? `${refusal.code}/${refusal.reason}` : 'accepted';
  };
  return { doc: room.document, base, send };
}

type Room = ReturnType<typeof roomOn>;

const boxesOf = (doc: OrderedDocument) => [...doc.stories.keys()].filter(isTextBoxStoryName);

/** The object's text box in the file, or the last one: a moved copy's or a new one. */
const sourceBox = (r: Room) => boxesOf(r.doc)[0] ?? '';
const lastBox = (r: Room) => boxesOf(r.doc).at(-1) ?? '';

const inBox = (doc: OrderedDocument, box: string, n: number) => {
  const view = orderedViewParagraph(doc, box, 0);
  if (!view) {
    throw new Error(`no paragraph in ${box}`);
  }

  return orderedPlaceAt(view, n);
};

const edit = (box: string) => ({ part: box, mode: 'suggest' }) as const;

/** The object, "￼" in "Alpha ￼ Omega.". */
const objectOf = (r: Room) => ({ ...EDIT, from: at(r.doc, 1, 6), to: at(r.doc, 1, 7) });

/** One change, made from the room as it is when it is sent. */
type Step = (r: Room) => object;

const moveObject: Step = (r) => ({ kind: 'move', ...objectOf(r), place: at(r.doc, 2, 0) });
const deleteObject: Step = (r) => ({ kind: 'delete', ...objectOf(r) });
const newBox: Step = (r) => ({
  kind: 'insert-object',
  ...EDIT,
  place: at(r.doc, 2, 3),
  object: { type: 'textbox', extent: { cx: 1_270_000 } },
});
const moveAlpha: Step = (r) => ({
  kind: 'move',
  ...EDIT,
  from: at(r.doc, 1, 0),
  to: at(r.doc, 1, 5),
  place: at(r.doc, 2, 0),
});
const boldAlpha: Step = (r) => ({
  kind: 'format',
  ...EDIT,
  from: at(r.doc, 1, 0),
  to: at(r.doc, 1, 5),
  properties: [{ localName: 'b' }],
});

/** A pasted paragraph, with its mark. */
const PASTED = { e: 'w:p', c: [{ e: 'w:r', c: [{ e: 'w:t', c: ['Pasted.'] }] }] };

/** An edit of each kind in a text box's first paragraph ("Box text"). */
const IN_BOX: Record<string, (r: Room, box: string) => object> = {
  typing: (r, box) => ({ kind: 'insert', ...edit(box), place: inBox(r.doc, box, 3), text: ' new' }),
  deletion: (r, box) => ({
    kind: 'delete',
    ...edit(box),
    from: inBox(r.doc, box, 0),
    to: inBox(r.doc, box, 3),
  }),
  enter: (r, box) => ({ kind: 'split', ...edit(box), place: inBox(r.doc, box, 3) }),
  paste: (r, box) => ({
    kind: 'insert-fragment',
    ...edit(box),
    place: inBox(r.doc, box, 3),
    blocks: [PASTED],
    whole: true,
  }),
  format: (r, box) => ({
    kind: 'format',
    ...edit(box),
    from: inBox(r.doc, box, 0),
    to: inBox(r.doc, box, 3),
    properties: [{ localName: 'b' }],
  }),
  centred: (r, box) => ({
    kind: 'paragraph-property',
    ...edit(box),
    marks: [markOf(r.doc, 0, box)],
    properties: [{ localName: 'jc', attributes: { val: 'center' } }],
  }),
};

const inSource =
  (kind: string): Step =>
  (r) =>
    IN_BOX[kind]?.(r, sourceBox(r)) ?? {};
const inLast =
  (kind: string): Step =>
  (r) =>
    IN_BOX[kind]?.(r, lastBox(r)) ?? {};

/** Cy's words in his new, empty text box. */
const typeInNewBox: Step = (r) => ({
  kind: 'insert',
  ...edit(lastBox(r)),
  place: inBox(r.doc, lastBox(r), 0),
  text: 'Box text',
});

/** Send each step; the verdict of the first one refused, or `accepted`. */
function sendAll(r: Room, steps: readonly (readonly [Actor, Step])[]): string {
  for (const [who, step] of steps) {
    const verdict = r.send(who, step(r));
    if (verdict !== 'accepted') {
      return verdict;
    }
  }

  return 'accepted';
}

/** Each card decidable both ways: in the room, its fold, and the Word file live and reopened. */
async function expectDecidable(r: Room, label: string, cards: number): Promise<void> {
  expect([label, await checkEveryCard(r.doc, r.base, mediaStore(r.base), label)]).toEqual([
    label,
    cards,
  ]);
  await checkFold(r.doc, r.base, mediaStore(r.base), label);
  const file = orderedPackageBytes(r.doc, r.base, { blobs: mediaStore(r.base) });
  expect([label, cardSkips(r.doc, file)]).toEqual([label, []]);

  // The Word file opened again: its revisions are suggestions of the Word author's
  const reopened = roomOn(file, 2);
  expect([label, cardSkips(reopened.doc, file)]).toEqual([label, []]);
}

describe('one person: a revision inside another of theirs is one card', () => {
  const shapes: Record<string, readonly Step[]> = {
    'typing in their new text box': [newBox, typeInNewBox],
    'Enter in their new text box': [newBox, typeInNewBox, inLast('enter')],
    'a record on their moved-away words': [moveAlpha, boldAlpha],
  };
  for (const kind of ['enter', 'paste']) {
    shapes[`${kind} in their moved copy's text box`] = [moveObject, inLast(kind)];
  }

  for (const kind of ['format', 'centred']) {
    shapes[`${kind} in their moved-away object's text box`] = [moveObject, inSource(kind)];
  }

  for (const kind of ['typing', 'deletion', 'enter', 'paste']) {
    shapes[`${kind} in their struck object's text box`] = [deleteObject, inSource(kind)];
    shapes[`${kind} in their moved-away object's text box`] = [moveObject, inSource(kind)];
    shapes[`${kind} in a text box, then their strike of the object`] = [
      inSource(kind),
      deleteObject,
    ];
  }

  for (const [label, steps] of Object.entries(shapes)) {
    test(label, async () => {
      const r = roomOn(FILE);
      expect([
        label,
        sendAll(
          r,
          steps.map((step) => [CY, step] as const)
        ),
      ]).toEqual([label, 'accepted']);
      await expectDecidable(r, label, 1);
    });
  }

  test('their words in the moved copy, into another suggestion of theirs, join the move', async () => {
    const r = roomOn(FILE);
    expect(r.send(CY, { kind: 'insert', ...EDIT, place: at(r.doc, 0, 6), text: 'Z' })).toBe(
      'accepted'
    );
    const [typed = ''] = [...r.doc.suggestions.keys()];
    expect(r.send(CY, moveObject(r))).toBe('accepted');
    expect(r.send(CY, { ...IN_BOX.typing?.(r, lastBox(r)), into: typed })).toBe('accepted');
    expect(orderedCards(r.doc).map((card) => card.suggestions.length)).toEqual([2]);
    await expectDecidable(r, 'into', 1);
  });

  test("a record beside their moved words, or in their struck object's text box, keeps its own card", async () => {
    const beside = roomOn(FILE);
    expect(sendAll(beside, [[CY, moveAlpha]])).toBe('accepted');
    const mark = { ...EDIT, marks: [markOf(beside.doc, 1)], properties: [{ localName: 'b' }] };
    expect(beside.send(CY, { kind: 'mark-format', ...mark })).toBe('accepted');
    await expectDecidable(beside, 'beside', 2);

    const struck = roomOn(FILE);
    expect(
      sendAll(struck, [
        [CY, deleteObject],
        [CY, inSource('format')],
      ])
    ).toBe('accepted');
    await expectDecidable(struck, 'struck', 2);
  });
});

describe("the organiser's suggestion the engine decides with a party's, on no card", () => {
  const nested = 'policy-nested/nested';
  const shapes: Record<string, readonly (readonly [Actor, Step])[]> = {
    "a record in a party's moved-away object's text box": [
      [CY, moveObject],
      [OLGA, inSource('format')],
    ],
    "a record on a party's moved-away words": [
      [CY, moveAlpha],
      [OLGA, boldAlpha],
    ],
    "typing in a party's new, empty text box": [
      [CY, newBox],
      [OLGA, typeInNewBox],
    ],
  };
  for (const kind of ['typing', 'deletion', 'enter', 'paste']) {
    shapes[`${kind} in a party's struck object's text box`] = [
      [CY, deleteObject],
      [OLGA, inSource(kind)],
    ];
    shapes[`${kind} in a party's moved-away object's text box`] = [
      [CY, moveObject],
      [OLGA, inSource(kind)],
    ];
    shapes[`a strike of an object whose text box shows a party's ${kind}`] = [
      [CY, inSource(kind)],
      [OLGA, deleteObject],
    ];
  }

  for (const [label, steps] of Object.entries(shapes)) {
    test(`${label}: nested`, () => {
      const r = roomOn(FILE);
      expect([label, sendAll(r, steps)]).toEqual([label, nested]);
      expect(r.doc.suggestions.size).toBe(steps.length - 1);
    });
  }

  test('one a card holds with theirs, or the engine decides apart, passes', async () => {
    const shapes: Record<string, readonly (readonly [Actor, Step])[]> = {
      "typing in a party's moved copy (their card)": [
        [CY, moveObject],
        [OLGA, inLast('typing')],
      ],
      "a record in a party's new text box (their card)": [
        [CY, newBox],
        [CY, typeInNewBox],
        [OLGA, inLast('format')],
      ],
      "a record in a party's struck object's text box (apart)": [
        [CY, deleteObject],
        [OLGA, inSource('format')],
      ],
    };
    for (const [label, steps] of Object.entries(shapes)) {
      const r = roomOn(FILE);
      expect([label, sendAll(r, steps)]).toEqual([label, 'accepted']);
      const cards = orderedCards(r.doc).length;
      await expectDecidable(r, label, cards);
    }
  });

  test("a party's change stays nested, and the organiser's direct edit passes", () => {
    const party = roomOn(FILE);
    expect(
      sendAll(party, [
        [CY, deleteObject],
        [BOB, inSource('typing')],
      ])
    ).toBe('policy-nested/nested');

    const direct = roomOn(FILE);
    expect(direct.send(CY, deleteObject(direct))).toBe('accepted');
    const typing = { ...IN_BOX.typing?.(direct, sourceBox(direct)), mode: 'edit' };
    expect(direct.send(OLGA, typing)).toBe('accepted');
  });
});

describe("the organiser's paste in a party's insertion: one card, also in a room opened from the file", () => {
  // Compose writes a paste's words and its new paragraph marks with a `w:id` each, so a room
  // opened from the Word file reads two suggestions of the organiser's, side by side. Join 3
  // reads a run of one person's insertions, so both stay on the party's card, as they are live
  // and as the editor alone reads them (one insertion). Apart, the plan tied each to the party's
  // object or cell, and no card could be decided alone (`incomplete-group`).
  const pasteTwoAtEnd: Step = (r) => ({
    kind: 'insert-fragment',
    ...edit(lastBox(r)),
    place: inBox(r.doc, lastBox(r), 8),
    blocks: [PASTED, { e: 'w:p', c: [{ e: 'w:r', c: [{ e: 'w:t', c: ['Second.'] }] }] }],
    whole: true,
  });
  /** Enter after the words `inLast('typing')` put in ("Box new text"). */
  const enterAfterTyping: Step = (r) => ({
    kind: 'split',
    ...edit(lastBox(r)),
    place: inBox(r.doc, lastBox(r), 7),
  });
  const shapes: Record<string, readonly (readonly [Actor, Step])[]> = {
    "a paste in a party's moved copy's text box": [
      [CY, moveObject],
      [OLGA, inLast('paste')],
    ],
    "a paste of two paragraphs at the end of a party's moved copy's words": [
      [CY, moveObject],
      [OLGA, pasteTwoAtEnd],
    ],
    "a paste in a party's new text box": [
      [CY, newBox],
      [CY, typeInNewBox],
      [OLGA, inLast('paste')],
    ],
    "Enter right after the organiser's own words in a party's moved copy": [
      [CY, moveObject],
      [OLGA, inLast('typing')],
      [OLGA, enterAfterTyping],
    ],
  };
  const expectOneCard = async (r: Room, label: string) => {
    await expectDecidable(r, label, 1);
    const file = orderedPackageBytes(r.doc, r.base, { blobs: mediaStore(r.base) });
    expect([label, orderedCards(roomOn(file, 2).doc).length]).toEqual([label, 1]);
  };

  for (const [label, steps] of Object.entries(shapes)) {
    test(label, async () => {
      const r = roomOn(FILE);
      expect([label, sendAll(r, steps)]).toEqual([label, 'accepted']);
      await expectOneCard(r, label);
    });
  }

  test("a paste in a party's new column's cell", async () => {
    const r = roomOn(TABLE_FILE);
    const first = opens(r.doc, 'tc')[0];
    if (!first) {
      throw new Error('no cell');
    }

    expect(
      sendAll(r, [
        [CY, () => ({ kind: 'insert-column', ...EDIT, cell: addressOf(first), where: 'right' })],
        [CY, () => ({ kind: 'insert', ...EDIT, place: at(r.doc, 2, 0), text: 'Col words' })],
        [
          OLGA,
          () => ({
            kind: 'insert-fragment',
            ...EDIT,
            place: at(r.doc, 2, 3),
            blocks: [PASTED],
            whole: true,
          }),
        ],
      ])
    ).toBe('accepted');
    await expectOneCard(r, 'cell');
  });
});
