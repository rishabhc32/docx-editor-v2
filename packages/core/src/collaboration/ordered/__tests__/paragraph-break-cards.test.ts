// One person's insertion or deletion over a paragraph break: Word and the editor alone review a
// paragraph mark and the words beside it as one insertion or deletion when one author made them
// in one editing moment (`mergeParagraphBreakEdits`), whatever their `w:id`s. A Word file writes
// the marks, and each paragraph's struck runs, with a `w:id` of their own, so a room opened from
// it reads one change as several suggestions. The room's cards join them (join 6), live and in a
// room opened from the saved file, and each card decides both ways.

import { describe, expect, test } from 'bun:test';
import { applyOrderedChange } from '../change/apply.ts';
import { openOrderedWordFile } from '../client/open.ts';
import { orderedViewParagraph } from '../compose/compose.ts';
import { orderedPackageBytes } from '../compose/package.ts';
import { orderedCardOf } from '../card-of.ts';
import { orderedCards } from '../decide.ts';
import { orderedPlaceAt } from '../edits/places.ts';
import { isTextBoxStoryName } from '../model/text-boxes.ts';
import type { OrderedDocument } from '../model/types.ts';
import { OrderedRoom } from '../room/room.ts';
import { suggestionsOnlyPolicy } from '../room/suggestions-only.ts';
import { cardSkips, itemsOverCards } from './card-plan.ts';
import { at, EDIT, markOf } from './change-apply-fixture.ts';
import { checkEveryCard, mediaStore } from './fold-check.ts';
import { actor } from './room-harness.ts';
import { bodyOf, docx, MATRIX_EXTRAS, MATRIX_ITEMS } from './word-fixtures.ts';

const fileOf = (key: string) => {
  const item = MATRIX_ITEMS.find((found) => found.key === key);
  if (!item) {
    throw new Error(`no ${key} item`);
  }

  return docx(bodyOf(item), MATRIX_EXTRAS);
};

/** "Before the item." / "Alpha ￼ Omega." (a text box saying "Box text") / "After the item." */
const FILE = fileOf('textbox');
/** "Before the item." / a table, its first cell "Alpha middle Omega." / "After the item." */
const TABLE_FILE = fileOf('table');

const ANA = actor('Ana', 'ana-1', 'party');
const CY = actor('Cy', 'cy-1', 'party');
const OLGA = actor('Olga', 'olga-1', 'organiser');
type Actor = typeof CY;

/** A room on a Word file, whose clock moves `step` milliseconds at each change. */
function roomOn(file: Uint8Array, n = 1, step = 1000) {
  let tick = 0;
  const { document, base } = openOrderedWordFile(file, { file: n });
  const room = new OrderedRoom({
    document,
    applyChange: (doc, change, ctx) => void applyOrderedChange(doc, change, ctx),
    policy: suggestionsOnlyPolicy(),
    now: () => Date.UTC(2026, 9, 30) + step * tick++,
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

/** One change, made from the room as it is when it is sent. */
type Step = readonly [Actor, (r: Room) => object];

const para = (text: string) => ({ e: 'w:p', c: [{ e: 'w:r', c: [{ e: 'w:t', c: [text] }] }] });

const paste = (who: Actor, index: number, n: number, texts: readonly string[]): Step => [
  who,
  (r) => ({
    kind: 'insert-fragment',
    ...EDIT,
    place: at(r.doc, index, n),
    blocks: texts.map(para),
    whole: true,
  }),
];
const type = (who: Actor, index: number, n: number, text: string): Step => [
  who,
  (r) => ({ kind: 'insert', ...EDIT, place: at(r.doc, index, n), text }),
];
const enter = (who: Actor, index: number, n: number): Step => [
  who,
  (r) => ({ kind: 'split', ...EDIT, place: at(r.doc, index, n) }),
];
const strike = (who: Actor, from: [number, number], to: [number, number]): Step => [
  who,
  (r) => ({ kind: 'delete', ...EDIT, from: at(r.doc, ...from), to: at(r.doc, ...to) }),
];
const join = (who: Actor, index: number): Step => [
  who,
  (r) => ({ kind: 'join', ...EDIT, mark: markOf(r.doc, index) }),
];

/** The text box's first paragraph ("Box text"), at `n`. */
const inBox = (doc: OrderedDocument, n: number) => {
  const box = [...doc.stories.keys()].find(isTextBoxStoryName) ?? '';
  const view = orderedViewParagraph(doc, box, 0);
  if (!view) {
    throw new Error('no text box');
  }

  return { part: box, mode: 'suggest', place: orderedPlaceAt(view, n) } as const;
};

/** Each suggestion's card, as the card of one suggestion gives it, where it differs. */
function cardsApart(doc: OrderedDocument): string[] {
  const out: string[] = [];
  for (const card of orderedCards(doc)) {
    for (const id of card.suggestions) {
      const one = orderedCardOf(doc, id)?.suggestions ?? [];
      if (one.join(' ') !== card.suggestions.join(' ')) {
        out.push(`${id}: ${one.join(' ')} / ${card.suggestions.join(' ')}`);
      }
    }
  }

  return out;
}

interface Shape {
  readonly file?: Uint8Array;
  readonly steps: readonly Step[];
  /** The clock's step between changes, in milliseconds. */
  readonly step?: number;
}

/**
 * Send a shape's changes, then read the room's cards live and in a new room opened from the Word
 * file it writes: their count, the editor alone's items over two cards, and each card decided
 * both ways (in the room, and by the engine's plan on the file).
 */
async function cardsOf(label: string, shape: Shape) {
  const r = roomOn(shape.file ?? FILE, 1, shape.step);
  for (const [who, make] of shape.steps) {
    expect([label, r.send(who, make(r))]).toEqual([label, 'accepted']);
  }

  const file = orderedPackageBytes(r.doc, r.base, { blobs: mediaStore(r.base) });
  const reopened = roomOn(file, 2);
  for (const [room, name] of [
    [r, label],
    [reopened, `${label}, reopened`],
  ] as const) {
    const cards = orderedCards(room.doc).length;
    expect([name, await checkEveryCard(room.doc, room.base, mediaStore(room.base), name)]).toEqual([
      name,
      cards,
    ]);
    expect([name, cardSkips(room.doc, file), cardsApart(room.doc)]).toEqual([name, [], []]);
  }

  return {
    live: orderedCards(r.doc).length,
    reopened: orderedCards(reopened.doc).length,
    over: [...itemsOverCards(r.doc, file), ...itemsOverCards(reopened.doc, file)],
  };
}

describe("one person's change over a paragraph break is one card, live and reopened", () => {
  const shapes: Record<string, Shape> = {
    'a pasted paragraph': { steps: [paste(CY, 2, 0, ['Pasted.'])] },
    'two pasted paragraphs in the middle of a paragraph': {
      steps: [paste(CY, 2, 5, ['Pasted.', 'Second.'])],
    },
    'two pasted paragraphs in a cell': {
      file: TABLE_FILE,
      steps: [paste(CY, 1, 0, ['Pasted.', 'Second.'])],
    },
    'a deletion over a paragraph mark': { steps: [strike(CY, [0, 7], [1, 3])] },
    'a deletion of two paragraphs': { steps: [strike(CY, [0, 3], [2, 3])] },
    'words, then Enter at their end': {
      steps: [type(CY, 0, 16, ' Cy words'), enter(CY, 0, 25)],
    },
    'Enter, then words in the new paragraph': {
      steps: [enter(CY, 0, 16), type(CY, 1, 0, 'Cy words')],
    },
    'Enter twice': { steps: [enter(CY, 2, 0), enter(CY, 2, 0)] },
    'a deletion of words, then the join after them': {
      steps: [strike(CY, [0, 7], [0, 16]), join(CY, 0)],
    },
    'a join, then a deletion of the words before it': {
      steps: [join(CY, 0), strike(CY, [0, 7], [0, 16])],
    },
    'words in a text box, then Enter': {
      steps: [
        [CY, (r) => ({ kind: 'insert', ...inBox(r.doc, 0), text: 'Cy ' })],
        [CY, (r) => ({ kind: 'split', ...inBox(r.doc, 3) })],
      ],
    },
  };
  for (const [label, shape] of Object.entries(shapes)) {
    test(label, async () => {
      expect([label, await cardsOf(label, shape)]).toEqual([
        label,
        { live: 1, reopened: 1, over: [] },
      ]);
    });
  }
});

describe('the join holds one person and one editing moment', () => {
  test("two people's new paragraphs side by side keep a card each", async () => {
    const label = 'two new paragraphs';
    const shape = { steps: [paste(CY, 2, 0, ['Cy words.']), paste(ANA, 2, 0, ['Ana words.'])] };
    expect(await cardsOf(label, shape)).toEqual({ live: 2, reopened: 2, over: [] });
  });

  test("another person's Enter after a party's words keeps a card of its own", async () => {
    const label = 'words and an Enter';
    const shape = { steps: [type(ANA, 0, 16, ' Ana words'), enter(CY, 0, 26)] };
    expect(await cardsOf(label, shape)).toEqual({ live: 2, reopened: 2, over: [] });
  });

  test("the organiser's paste in a party's new paragraph stays on its card", async () => {
    const label = 'a paste in a new paragraph';
    const shape = { steps: [paste(CY, 2, 0, ['Cy words.']), paste(OLGA, 2, 3, ['Pasted.'])] };
    expect(await cardsOf(label, shape)).toEqual({ live: 1, reopened: 1, over: [] });
  });

  test('words and an Enter two minutes apart are two cards, as the editor alone shows', async () => {
    const label = 'two minutes apart';
    const shape = { steps: [type(CY, 0, 16, ' Cy words'), enter(CY, 0, 25)], step: 120_000 };
    expect(await cardsOf(label, shape)).toEqual({ live: 2, reopened: 2, over: [] });
  });

  test("a deletion of another person's new words is apart from the struck mark after them", async () => {
    // Olga's struck words are a `w:del` inside Cy's `w:ins`, one revision deeper than her struck
    // mark, so the editor alone shows them apart: one card live (her one suggestion, on Cy's card),
    // two in a room opened from the Word file, each decided both ways
    const label = 'a deeper deletion';
    const shape = { steps: [type(CY, 0, 16, ' Cy words'), strike(OLGA, [0, 17], [1, 0])] };
    expect(await cardsOf(label, shape)).toEqual({ live: 1, reopened: 2, over: [] });
  });
});
