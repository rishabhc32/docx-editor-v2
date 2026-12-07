// A party's take-back of their own new words or mark while another person's pending record is
// on them (design D9): a strike of them, alone or with words around, a `retract`, or the undo of
// their own edit. Another person's format on the words goes with them, as in Word and the editor
// alone, which remove one's own insertion whole with the `w:rPrChange` in its runs, and as the
// organiser's reject of the words takes it: the format was on the party's card, decided with the
// words. Another person's deletion of the words, or their format or property change on the
// party's new mark, would shrink or lose a suggestion of its own: refused.

import { describe, expect, test } from 'bun:test';
import { orderedCardOf } from '../card-of.ts';
import { orderedViewParagraph } from '../compose/compose.ts';
import { orderedCards } from '../decide.ts';
import { orderedPlaceAt } from '../edits/places.ts';
import { loadOrderedPackage } from '../load/load.ts';
import { isHidden } from '../model/document.ts';
import { isTextBoxStoryName } from '../model/text-boxes.ts';
import { OrderedRoom } from '../room/room.ts';
import { suggestionsOnlyPolicy } from '../room/suggestions-only.ts';
import { actor, realApply } from './room-harness.ts';
import { alphaOmega, docx, MATRIX_EXTRAS, MATRIX_ITEMS, p, packageOf, t } from './word-fixtures.ts';

const OLGA = actor('Olga', 'olga-1', 'organiser');
const BEN = actor('Ben', 'ben-1', 'party');
const BODY = '/word/document.xml';
const NOTES = '/word/footnotes.xml';
const BENS = 'S:ben-1:1.1';
const OLGAS = 'S:olga-1:1.1';
const NOT_OWN = 'policy-not-own/others_suggestions';

const textBox = MATRIX_ITEMS.find((item) => item.key === 'textbox')?.xml ?? '';
const CELL =
  '<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/>' +
  `</w:tblGrid><w:tr><w:tc>${p(t('The cell fee.'))}</w:tc></w:tr></w:tbl>`;
const FILE = docx(p(t('The fee is 100 USD.')) + CELL + p(alphaOmega(textBox)), MATRIX_EXTRAS);

/** Where Ben types in each story: the story, the paragraph and the offset. */
const STORIES = {
  body: [BODY, 0, 4],
  cell: [BODY, 1, 4],
  // The note's paragraph is the footnotes part's third: the two separators come first
  note: [NOTES, 2, 1],
  'text box': ['box', 0, 4],
} as const;
const STORY_NAMES = Object.keys(STORIES) as (keyof typeof STORIES)[];

/** A room on the file, with Ben's words "new " typed in a story. */
function withBensWords(story: keyof typeof STORIES) {
  let tick = 0;
  const room = new OrderedRoom({
    document: loadOrderedPackage(packageOf(FILE)),
    applyChange: realApply,
    policy: suggestionsOnlyPolicy(),
    now: () => Date.UTC(2026, 11, 5) + 1000 * tick++,
  });
  const doc = room.document;
  const [named, index, offset] = STORIES[story];
  const part =
    named === 'box' ? ([...doc.stories.keys()].find(isTextBoxStoryName) ?? named) : named;
  const counters = new Map<string, number>();
  const send = (who: typeof BEN, change: Record<string, unknown>) => {
    const k = (counters.get(who.namespace) ?? 0) + 1;
    counters.set(who.namespace, k);
    const edit = change.kind === 'retract' ? {} : { part, mode: 'suggest' };
    const result = room.submit(who, [{ v: 1, id: `${who.namespace}:${k}`, ...edit, ...change }]);
    const refusal = result.refused[0];
    return refusal ? `${refusal.code}${refusal.reason ? `/${refusal.reason}` : ''}` : 'accepted';
  };
  const view = (paragraph: number = index) => {
    const found = orderedViewParagraph(doc, part, paragraph);
    if (!found) {
      throw new Error(`no paragraph ${paragraph}`);
    }

    return found;
  };

  /** The place `n` characters after Ben's caret, now; in the paragraph after it with `next`. */
  const at = (n: number, next = false) =>
    next ? orderedPlaceAt(view(index + 1), n) : orderedPlaceAt(view(), offset + n);
  const mark = () => ({ space: view().mark.space, offset: view().mark.offset });
  const text = () =>
    view()
      .chars.map((c) => c.ch)
      .join('');
  const original = text();
  expect(send(BEN, { kind: 'insert', place: at(0), text: 'new ' })).toBe('accepted');

  /** Whether a suggestion shows on no item and no card holds it. */
  const gone = (id: string) =>
    [...(doc.labelled.get(id) ?? [])].every((item) => isHidden(doc, item)) &&
    orderedCards(doc).every((card) => !card.suggestions.includes(id));
  return { doc, send, at, mark, text, original, gone };
}

type Room = ReturnType<typeof withBensWords>;

const UNDERLINE = [{ localName: 'u', attributes: { val: 'single' } }];

describe('another person’s format on a party’s own new words goes with them', () => {
  const takeBacks = {
    'a strike of the words': (r: Room) =>
      r.send(BEN, { kind: 'delete', from: r.at(0), to: r.at(4) }),
    'a strike over them and the words around': (r: Room) =>
      r.send(BEN, { kind: 'delete', from: r.at(-1), to: r.at(5) }),
    'a retract': (r: Room) => r.send(BEN, { kind: 'retract', suggestions: [BENS] }),
  };
  for (const [takeBack, send] of Object.entries(takeBacks)) {
    test(`${takeBack}: allowed in every story, the format goes`, () => {
      for (const story of STORY_NAMES) {
        const room = withBensWords(story);
        const format = { kind: 'format', from: room.at(1), to: room.at(4), properties: UNDERLINE };
        expect(room.send(OLGA, format)).toBe('accepted');
        // Her format is inside his insertion: one card, decided with his words
        expect(orderedCardOf(room.doc, OLGAS)?.suggestions).toEqual([BENS, OLGAS]);
        expect({ story, verdict: send(room) }).toEqual({ story, verdict: 'accepted' });
        // Struck words around his still show
        expect(room.text()).toBe(room.original);
        expect(room.gone(BENS) && room.gone(OLGAS)).toBe(true);
      }
    });
  }

  test('the undo of the party’s own edit: allowed in every story, the format goes', () => {
    for (const story of STORY_NAMES) {
      const room = withBensWords(story);
      const typed = room.text();
      expect(room.send(BEN, { kind: 'insert', place: room.at(4), text: 'big ' })).toBe('accepted');
      const format = { kind: 'format', from: room.at(4), to: room.at(7), properties: UNDERLINE };
      expect(room.send(OLGA, format)).toBe('accepted');
      const undo = { kind: 'retract', suggestions: [], undo: ['ben-1:2'] };
      expect({ story, verdict: room.send(BEN, undo) }).toEqual({ story, verdict: 'accepted' });
      expect(room.text()).toBe(typed);
      expect(room.gone(OLGAS)).toBe(true);
    }
  });
});

describe('another person’s deletion of a party’s own new words, or record on their new mark', () => {
  const records = {
    'a deletion of the words': (r: Room) =>
      r.send(OLGA, { kind: 'delete', from: r.at(1), to: r.at(3) }),
    'a format of the new mark': (r: Room) =>
      r.send(OLGA, { kind: 'mark-format', marks: [r.mark()], properties: UNDERLINE }),
    'a property of the new paragraph': (r: Room) =>
      r.send(OLGA, {
        kind: 'paragraph-property',
        marks: [r.mark()],
        properties: [{ localName: 'jc', attributes: { val: 'center' } }],
      }),
  };
  for (const [record, make] of Object.entries(records)) {
    test(`${record}: a strike or a retract is refused in every story`, () => {
      for (const story of STORY_NAMES) {
        const room = withBensWords(story);
        // His new mark after his words, a suggestion of its own
        expect(room.send(BEN, { kind: 'split', place: room.at(4) })).toBe('accepted');
        expect(make(room)).toBe('accepted');
        const words = record === 'a deletion of the words';
        const strike = words
          ? { kind: 'delete', from: room.at(0), to: room.at(4) }
          : { kind: 'delete', from: room.at(4), to: room.at(0, true) };
        const retract = { kind: 'retract', suggestions: [words ? BENS : 'S:ben-1:2.1'] };
        expect({ story, strike: room.send(BEN, strike), retract: room.send(BEN, retract) }).toEqual(
          { story, strike: NOT_OWN, retract: NOT_OWN }
        );
      }
    });
  }
});
