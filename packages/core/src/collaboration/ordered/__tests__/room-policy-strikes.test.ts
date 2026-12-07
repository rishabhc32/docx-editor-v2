// A party's deletion or join is judged by what it strikes (design D9): a range or a target that
// reaches another person's pending new cell, row or table but strikes nothing there writes nothing
// in their suggestion and passes; a strike of their inserted words, mark or note, or of words in
// their new container, is nested in it. After each allowed change, the organiser decides every
// card alone, both ways.

import { describe, expect, test } from 'bun:test';
import { orderedCardOf } from '../card-of.ts';
import { orderedViewParagraph } from '../compose/compose.ts';
import { orderedPlaceAt, type OrderedPlace } from '../edits/places.ts';
import { loadOrderedPackage } from '../load/load.ts';
import type { OrderedDocument } from '../model/types.ts';
import { OrderedRoom } from '../room/room.ts';
import { suggestionsOnlyPolicy } from '../room/suggestions-only.ts';
import { addressOf, BODY, load, opens } from './change-apply-fixture.ts';
import { actor, realApply } from './room-harness.ts';
import { docx, MATRIX_EXTRAS, p, packageOf, t } from './word-fixtures.ts';

const OLGA = actor('Olga', 'olga-1', 'organiser');
const ANA = actor('Ana', 'ana-1', 'party');
const BEN = actor('Ben', 'ben-1', 'party');
const NOTES = '/word/footnotes.xml';
const EDIT = { part: BODY, mode: 'suggest' } as const;
const ANAS = 'S:ana-1:1.1';
const BENS = 'S:ben-1:1.1';

/** A room on the change apply fixture: paragraphs 4 to 7 are the cells A1, B1, A2 and B2. */
function setup(document: OrderedDocument = load()) {
  let tick = 0;
  const room = new OrderedRoom({
    document,
    applyChange: realApply,
    policy: suggestionsOnlyPolicy(),
    now: () => Date.UTC(2026, 11, 3) + 1000 * tick++,
  });
  const doc = room.document;
  const counters = new Map<string, number>();
  const send = (who: typeof ANA, change: Record<string, unknown>) => {
    const k = (counters.get(who.namespace) ?? 0) + 1;
    counters.set(who.namespace, k);
    const result = room.submit(who, [{ v: 1, id: `${who.namespace}:${k}`, ...change }]);
    const refusal = result.refused[0];
    return refusal ? `${refusal.code}${refusal.reason ? `/${refusal.reason}` : ''}` : 'accepted';
  };
  const view = (index: number, story = BODY) => {
    const found = orderedViewParagraph(doc, story, index);
    if (!found) {
      throw new Error(`no paragraph ${index}`);
    }

    return found;
  };

  /** The place before the n-th shown character of paragraph `index`, now. */
  const at = (index: number, n: number, story = BODY): OrderedPlace =>
    orderedPlaceAt(view(index, story), n);
  const markOf = (index: number): OrderedPlace => ({
    space: view(index).mark.space,
    offset: view(index).mark.offset,
  });
  const textOf = (index: number) =>
    view(index)
      .chars.map((c) => c.ch)
      .join('');

  /** The organiser's decision on the card that holds `id`, as she sees it now. */
  const decide = (id: string, status: 'accepted' | 'rejected') => {
    const card = orderedCardOf(doc, id)?.suggestions ?? [];
    const seen = card.map((s) => ({ suggestion: s, version: doc.suggestions.get(s)?.version }));
    return send(OLGA, { kind: 'decide', cards: [{ suggestions: seen }], status });
  };
  return { doc, send, at, markOf, textOf, decide };
}

type Room = ReturnType<typeof setup>;

/** Ana's new container in the fixture, empty: the shown paragraphs it holds or adds. */
const CONTAINERS = {
  // A column right of A1: her cells are paragraphs 5 and 8
  column: (room: Room) =>
    room.send(ANA, {
      kind: 'insert-column',
      ...EDIT,
      cell: addressOf(opens(room.doc, 'tc')[0]!),
      where: 'right',
    }),
  // A row below A1 and B1: her cells are paragraphs 6 and 7
  row: (room: Room) =>
    room.send(ANA, {
      kind: 'insert-row',
      ...EDIT,
      row: addressOf(opens(room.doc, 'tr')[0]!),
      where: 'below',
    }),
  // A table before "Due in 30 days.": her new paragraph 8 after B2, and her cells 9 and 10
  table: (room: Room) =>
    room.send(ANA, {
      kind: 'insert-table',
      ...EDIT,
      place: room.at(8, 0),
      rows: 1,
      columns: 2,
      columnWidth: 2000,
    }),
} as const;

/** A room with Ana's new container. */
function withAnas(container: keyof typeof CONTAINERS): Room {
  const room = setup();
  expect(CONTAINERS[container](room)).toBe('accepted');
  return room;
}

/** The suggestions with a struck unit or mark in paragraph `index`, each once. */
function strikersOf(doc: OrderedDocument, index: number): string[] {
  const view = orderedViewParagraph(doc, BODY, index);
  const items = [...(view?.chars.map((c) => c.item) ?? []), ...(view ? [view.mark] : [])];
  return [...new Set(items.flatMap((item) => item.dels))];
}

/**
 * Each card is decided alone, both ways: Ana's and the party's. A fresh room for each decision,
 * as a decision is not taken back.
 */
function decidesEachAlone(build: () => Room, ids: readonly string[]): void {
  for (const id of ids) {
    for (const status of ['accepted', 'rejected'] as const) {
      const room = build();
      expect(orderedCardOf(room.doc, id)?.suggestions).toEqual([id]);
      expect({ id, status, verdict: room.decide(id, status) }).toEqual({
        id,
        status,
        verdict: 'accepted',
      });
      expect(room.doc.suggestions.get(id)?.status).toBe(status);
      for (const other of ids.filter((x) => x !== id)) {
        expect(room.doc.suggestions.get(other)?.status).toBe('pending');
      }
    }
  }
}

describe('a deletion or a join is judged by what it strikes', () => {
  // A range from the paragraph before Ana's empty container into the one after it strikes words
  // only outside it: an empty cell has no words, and no cell's last mark is struck (s10-3, bob:37,
  // through her new column's cell). Her new paragraph before her table ends next to a table, so
  // its mark is not struck either
  const ranges = [
    ['column', 4, 6],
    ['row', 5, 8],
    ['table', 7, 11],
  ] as const;
  for (const [container, from, to] of ranges) {
    test(`a range through another person’s empty new ${container} passes`, () => {
      const build = () => {
        const room = withAnas(container);
        const range = { from: room.at(from, 1), to: room.at(to, 1) };
        expect(room.send(BEN, { kind: 'delete', ...EDIT, ...range })).toBe('accepted');
        return room;
      };
      const { doc } = build();
      const between = Array.from({ length: to - from - 1 }, (_, k) => from + 1 + k);
      expect(between.map((k) => strikersOf(doc, k))).toEqual(between.map(() => []));
      expect([from, to].map((k) => strikersOf(doc, k))).toEqual([[BENS], [BENS]]);
      decidesEachAlone(build, [ANAS, BENS]);
    });
  }

  // s2-2 (ana:13): the join targets the last mark of a cell in another person's new column. The
  // engine joins no cell's last mark, so it changes nothing
  test('a join of the last mark of another person’s new cell changes nothing and passes', () => {
    const build = () => {
      const room = withAnas('column');
      expect(room.send(BEN, { kind: 'join', ...EDIT, mark: room.markOf(5) })).toBe('accepted');
      return room;
    };
    const { doc } = build();
    expect([...doc.suggestions.keys()]).toEqual([ANAS]);
    decidesEachAlone(build, [ANAS]);
  });

  // Ana's words in her new column's cell (5), row's cell (6) and table's cell (9)
  const filled = [
    ['column', 5, 4, 6],
    ['row', 6, 5, 8],
    ['table', 9, 7, 11],
  ] as const;
  for (const [container, cell, from, to] of filled) {
    test(`a range over words in another person’s new ${container} is nested`, () => {
      const room = withAnas(container);
      const words = { kind: 'insert', ...EDIT, place: room.at(cell, 0), text: 'new' };
      expect(room.send(ANA, words)).toBe('accepted');
      const through = { from: room.at(from, 1), to: room.at(to, 1) };
      expect(room.send(BEN, { kind: 'delete', ...EDIT, ...through })).toBe('policy-nested/nested');
      const inside = { from: room.at(cell, 1), to: room.at(cell, 2) };
      expect(room.send(BEN, { kind: 'delete', ...EDIT, ...inside })).toBe('policy-nested/nested');
    });
  }

  test('a strike of another person’s new words, mark or note is nested', () => {
    const words = setup();
    const typed = { kind: 'insert', ...EDIT, place: words.at(0, 4), text: 'new ' };
    expect(words.send(ANA, typed)).toBe('accepted');
    const over = { from: words.at(0, 2), to: words.at(0, 6) };
    expect(words.send(BEN, { kind: 'delete', ...EDIT, ...over })).toBe('policy-nested/nested');

    // Her new paragraph mark, joined (`join-in-others-insertion`) or reached by a range
    const mark = setup();
    expect(mark.send(ANA, { kind: 'split', ...EDIT, place: mark.at(0, 4) })).toBe('accepted');
    expect(mark.send(BEN, { kind: 'join', ...EDIT, mark: mark.markOf(0) })).toBe(
      'policy-nested/nested'
    );
    const across = { from: mark.at(0, 2), to: mark.at(1, 2) };
    expect(mark.send(BEN, { kind: 'delete', ...EDIT, ...across })).toBe('policy-nested/nested');

    // Her new note's reference
    const note = setup();
    const added = { place: note.at(0, 8), note: 'footnote', text: 'Note words' };
    expect(note.send(ANA, { kind: 'insert-note', ...EDIT, ...added })).toBe('accepted');
    const reference = { from: note.at(0, 6), to: note.at(0, 10) };
    expect(note.send(BEN, { kind: 'delete', ...EDIT, ...reference })).toBe('policy-nested/nested');
  });

  // A struck note reference strikes the note's text too (`strikeStruckNoteBodies`): over her new
  // words in the file's note, the deletion is inside her insertion (today's check:
  // `others_suggestions`). With no words of hers there, it passes
  test('a struck note reference is judged by the note text it strikes', () => {
    const reference =
      '<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:id="1"/></w:r>';
    const file = docx(p(t('Fee') + reference + t(' due.')), MATRIX_EXTRAS);
    const room = () => setup(loadOrderedPackage(packageOf(file)));
    const struck = (r: Room) => ({ kind: 'delete', ...EDIT, from: r.at(0, 2), to: r.at(0, 5) });
    const plain = room();
    expect(plain.send(BEN, struck(plain))).toBe('accepted');

    const typed = room();
    const words = { kind: 'insert', part: NOTES, mode: 'suggest', text: 'new ' };
    // The note's paragraph is the footnotes part's third: the two separators come first
    expect(typed.send(ANA, { ...words, place: typed.at(2, 3, NOTES) })).toBe('accepted');
    expect(typed.send(BEN, struck(typed))).toBe('policy-nested/nested');
  });
});
