// A party's content in place of a control's prompt while another person's comment starts or ends
// inside that prompt (found by a random room session). The content keeps the comment's markers at
// its edge (`valueContent`), so a reject shows the prompt again with the markers after it, or
// before it: the comment covers other words for good. Today's check compares the range of every
// other person's comment once the party's suggestions are taken back (`others_markers`); the room
// refuses such a fill as nested. A marker at the prompt's edge comes back where it was, and the
// party's own comment is theirs to move: both stay allowed.

import { describe, expect, test } from 'bun:test';
import { orderedCardSeen } from '../change/apply-decide.ts';
import { applyOrderedChange } from '../change/apply.ts';
import { orderedPackageBytes } from '../compose/package.ts';
import { orderedCards } from '../decide.ts';
import { openOrderedWordFile } from '../client/open.ts';
import type { OrderedDocument } from '../model/types.ts';
import { OrderedRoom } from '../room/room.ts';
import { suggestionsOnlyPolicy } from '../room/suggestions-only.ts';
import { addressOf, at, BODY, EDIT, opens, partsOf } from './change-apply-fixture.ts';
import { checkEveryCard, checkFold, mediaStore } from './fold-check.ts';
import { actor } from './room-harness.ts';
import { docx, MATRIX_EXTRAS, p, t } from './word-fixtures.ts';

const FACE = '<w:rStyle w:val="PlaceholderText"/>';
const START = '<w:commentRangeStart w:id="0"/>';
const END = '<w:commentRangeEnd w:id="0"/>';
const REFERENCE = '<w:r><w:commentReference w:id="0"/></w:r>';
const sdt = (props: string, content: string) =>
  `<w:sdt><w:sdtPr>${props}<w:showingPlcHdr/></w:sdtPr><w:sdtContent>${content}</w:sdtContent></w:sdt>`;
/** Word's prompt, with `before` after "Click " and `inside` after "Click or tap her". */
const prompt = (inside: string, before = '') =>
  t('Click ', FACE) + before + t('or tap her', FACE) + inside + t('e to enter text.', FACE);

interface Shape {
  readonly name: string;
  readonly file: Uint8Array;
  /** Where the prompt's words start: its line and offset. */
  readonly at: readonly [number, number];
}

/** An inline rich text control, or a plain text one. Cara's comment (`w:id` 0) is the file's. */
const inline = (before: string, content: string, props = '') =>
  docx(
    p(before + t('Prompt: ') + sdt(props, content) + t(' After.')) + p(t('Next.')),
    MATRIX_EXTRAS
  );
const block = (content: string, before = START) =>
  docx(p(before + t('Before.')) + sdt('', p(content)) + p(t('After.')), MATRIX_EXTRAS);

/** The comment starts or ends between two of the prompt's units. */
const INSIDE: readonly Shape[] = [
  { name: 'its end in an inline prompt', file: inline(START, prompt(END + REFERENCE)), at: [0, 8] },
  {
    name: 'its end in a plain text prompt',
    file: inline(START, prompt(END + REFERENCE), '<w:text/>'),
    at: [0, 8],
  },
  {
    name: 'all of it in an inline prompt',
    file: inline('', prompt(END + REFERENCE, START)),
    at: [0, 8],
  },
  { name: 'its end in a block prompt', file: block(prompt(END + REFERENCE)), at: [1, 0] },
];

/** The comment starts before the prompt's first unit and ends after its last. */
const EDGES: readonly Shape[] = [
  {
    name: 'it ends after an inline prompt, in the control',
    file: inline(START, prompt('') + END + REFERENCE),
    at: [0, 8],
  },
  {
    name: 'it starts and ends at an inline prompt’s edges',
    file: inline('', START + prompt('') + END + REFERENCE),
    at: [0, 8],
  },
  { name: 'it ends after a block prompt', file: block(prompt('') + END + REFERENCE), at: [1, 0] },
];

const CY = actor('Cy', 'cy-1', 'party');
const OLGA = actor('Olga', 'olga-1', 'organiser');

/** A party's fills: a value, and words typed over the prompt (a building block is direct only). */
const FILLS: Readonly<Record<string, (doc: OrderedDocument, shape: Shape) => object>> = {
  value: (doc) => ({
    kind: 'control-value',
    ...EDIT,
    control: addressOf((opens(doc, 'sdt')[0] ?? opens(doc, 'sdtBlock')[0])!),
    value: { kind: 'text', text: 'Party b' },
  }),
  typing: (doc, shape) => ({
    kind: 'insert',
    ...EDIT,
    place: at(doc, shape.at[0], shape.at[1] + 3),
    text: 'Party b',
  }),
};

function roomOn(file: Uint8Array) {
  let tick = 0;
  const { document, base } = openOrderedWordFile(file, { file: 1 });
  const room = new OrderedRoom({
    document,
    applyChange: (doc, change, ctx) => void applyOrderedChange(doc, change, ctx),
    policy: suggestionsOnlyPolicy(),
    now: () => Date.UTC(2026, 9, 30) + 1000 * tick++,
  });
  const counters = new Map<string, number>();
  const send = (who: typeof CY, change: object) => {
    const k = (counters.get(who.namespace) ?? 0) + 1;
    counters.set(who.namespace, k);
    const result = room.submit(who, [{ v: 1, id: `${who.namespace}:${k}`, ...change } as never]);
    const refusal = result.refused[0];
    return refusal ? `${refusal.code}${refusal.reason ? `/${refusal.reason}` : ''}` : 'accepted';
  };
  return { doc: room.document, base, send };
}

/** A body without its controls' properties: a reject names the block that keeps the prompt. */
const content = (xml = '') => xml.replace(/<w:sdtPr>.*?<\/w:sdtPr>/gs, '');

/**
 * The organiser's decision on the party's one card, live or in the saved Word file reopened: the
 * body's content after it.
 */
function decided(
  file: Uint8Array,
  fill: object,
  status: 'accepted' | 'rejected',
  reopen: boolean
): string {
  const live = roomOn(file);
  expect(live.send(CY, fill)).toBe('accepted');
  const { doc, send } = reopen ? roomOn(orderedPackageBytes(live.doc, live.base)) : live;
  const [card] = orderedCards(doc);
  const seen = card ? orderedCardSeen(doc, card.id) : undefined;
  expect(seen).toBeDefined();
  expect(send(OLGA, { kind: 'decide', cards: [{ suggestions: seen }], status })).toBe('accepted');
  return content(partsOf(doc)[0]);
}

describe("a party's fill over a prompt that holds another person's comment marker", () => {
  for (const shape of INSIDE) {
    test(`${shape.name}: each fill is nested, and the document stays as it was`, () => {
      for (const [kind, make] of Object.entries(FILLS)) {
        const { doc, send } = roomOn(shape.file);
        const before = partsOf(doc)[0];
        expect([kind, send(CY, make(doc, shape))]).toEqual([kind, 'policy-nested/nested']);
        expect(partsOf(doc)[0]).toBe(before);
      }
    });
  }

  for (const shape of EDGES) {
    test(`${shape.name}: each fill is allowed, and a reject gives the range back, after a reopen too`, async () => {
      for (const [kind, make] of Object.entries(FILLS)) {
        const original = content(partsOf(roomOn(shape.file).doc)[0]);
        const fill = make(roomOn(shape.file).doc, shape);
        for (const reopen of [false, true]) {
          const rejected = decided(shape.file, fill, 'rejected', reopen);
          expect({ kind, reopen, rejected }).toEqual({ kind, reopen, rejected: original });
          expect(decided(shape.file, fill, 'accepted', reopen)).toContain('Party b');
        }

        const { doc, base, send } = roomOn(shape.file);
        expect(send(CY, fill)).toBe('accepted');
        await checkFold(doc, base, mediaStore(base), `${shape.name}, ${kind}`);
        expect(await checkEveryCard(doc, base, mediaStore(base), `${shape.name}, ${kind}`)).toBe(1);
      }
    });
  }

  test("the party's own comment inside the prompt: the fill is allowed and decided both ways", async () => {
    const plain: readonly Shape[] = [
      { name: 'an inline prompt', file: inline('', prompt('')), at: [0, 8] },
      { name: 'a block prompt', file: block(prompt(''), ''), at: [1, 0] },
    ];
    for (const shape of plain) {
      const { doc, base, send } = roomOn(shape.file);
      const [line, offset] = shape.at;
      const comment = { kind: 'comment', part: BODY, text: 'Mine' };
      const range = { from: at(doc, line, offset + 2), to: at(doc, line, offset + 9) };
      expect(send(CY, { ...comment, ...range })).toBe('accepted');
      expect(send(CY, FILLS.value!(doc, shape))).toBe('accepted');
      await checkFold(doc, base, mediaStore(base), `own, ${shape.name}`);
      expect(await checkEveryCard(doc, base, mediaStore(base), `own, ${shape.name}`)).toBe(1);
    }
  });
});
