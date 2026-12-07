// A party's change and another person's pending table, row or cell insertion or deletion that
// holds the other: the engine decides the container with everything in it as one group
// (`planRevisionBatch`), so when no card holds both, neither card could be decided
// (`incomplete-group`). The room refuses such a change as nested. One the card holds with the
// container, such as a paragraph change in their new row, is decided with it, both ways.
//
// Found in the hunt's rooms: a party's column deletion over a cell that holds another person's
// new nested table, a party's words typed in a row another person struck, and a party's cell op
// whose records reach another person's new column cell.

import { describe, expect, test } from 'bun:test';
import { applyOrderedChange } from '../change/apply.ts';
import { orderedCardOf } from '../card-of.ts';
import { orderedViewParagraph } from '../compose/compose.ts';
import { orderedPlaceAt, type OrderedPlace } from '../edits/places.ts';
import { OrderedRoom } from '../room/room.ts';
import { suggestionsOnlyPolicy } from '../room/suggestions-only.ts';
import { addressOf, BODY, load, opens } from './change-apply-fixture.ts';
import { actor, snapshot } from './room-harness.ts';

const OLGA = actor('Olga', 'olga-1', 'organiser');
const ANA = actor('Ana', 'ana-1', 'party');
const BEN = actor('Ben', 'ben-1', 'party');
const EDIT = { part: BODY, mode: 'suggest' } as const;
const NESTED = 'policy-nested/nested';
const BOTH_WAYS = ['accepted: accepted', 'rejected: accepted'];
const CENTRE = [{ localName: 'jc', attributes: { val: 'center' } }];
const HEIGHT = { op: 'setTableRowHeight', heightTwips: 600 };

/**
 * A room on the change apply fixture: its table has the rows "A1 B1" and "A2 B2", the shown
 * paragraphs 4 to 7.
 */
function setup() {
  let tick = 0;
  const room = new OrderedRoom({
    document: load(),
    applyChange: (doc, change, ctx) => void applyOrderedChange(doc, change, ctx),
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
    return refusal ? `${refusal.code}/${refusal.reason ?? ''}` : 'accepted';
  };
  const view = (index: number) => {
    const found = orderedViewParagraph(doc, BODY, index);
    if (!found) throw new Error(`no paragraph ${index}`);
    return found;
  };
  const at = (index: number, n: number): OrderedPlace => orderedPlaceAt(view(index), n);
  const markOf = (index: number): OrderedPlace => {
    const { mark } = view(index);
    return { space: mark.space, offset: mark.offset };
  };
  const open = (token: string, k = 0) => {
    const item = opens(doc, token)[k];
    if (!item) throw new Error(`no ${token} ${k}`);
    return addressOf(item);
  };
  return { doc, send, at, markOf, open };
}

type Room = ReturnType<typeof setup>;
type Change = (room: Room) => Record<string, unknown>;

/** Run a room's changes, then the organiser's accept and reject of a suggestion's card. */
function decisions(steps: (room: Room) => void, suggestion: string): string[] {
  return (['accepted', 'rejected'] as const).map((status) => {
    const room = setup();
    steps(room);
    const seen = (orderedCardOf(room.doc, suggestion)?.suggestions ?? []).map((id) => ({
      suggestion: id,
      version: room.doc.suggestions.get(id)?.version,
    }));
    return `${status}: ${room.send(OLGA, { kind: 'decide', cards: [{ suggestions: seen }], status })}`;
  });
}

/**
 * Ben's change, then another person's (Ana's by default): refused as nested with the document as
 * it was, and Ben's card decided both ways.
 */
function refusedNested(theirs: Change, change: Change, who = ANA): void {
  const steps = (room: Room) => {
    expect(room.send(BEN, theirs(room))).toBe('accepted');
    const before = snapshot(room.doc);
    expect(room.send(who, change(room))).toBe(NESTED);
    expect(snapshot(room.doc)).toEqual(before);
  };
  expect(decisions(steps, 'S:ben-1:1.1')).toEqual(BOTH_WAYS);
}

const words: Change = (room) => ({ kind: 'insert', ...EDIT, place: room.at(4, 1), text: 'xy' });
const format: Change = (room) => ({
  kind: 'format',
  ...EDIT,
  from: room.at(4, 0),
  to: room.at(4, 1),
  properties: [{ localName: 'b' }],
});
const centre: (index: number) => Change = (index) => (room) => ({
  kind: 'paragraph-property',
  ...EDIT,
  marks: [room.markOf(index)],
  properties: CENTRE,
});
const height: (k: number) => Change = (k) => (room) => ({
  kind: 'table-property',
  ...EDIT,
  on: [room.open('tr', k)],
  op: HEIGHT,
});
const deleteRow: Change = (room) => ({ kind: 'delete-row', ...EDIT, row: room.open('tr') });
const deleteColumn: Change = (room) => ({ kind: 'delete-column', ...EDIT, cell: room.open('tc') });
const newRow: Change = (room) => ({
  kind: 'insert-row',
  ...EDIT,
  row: room.open('tr'),
  where: 'below',
});
const newColumn: Change = (room) => ({
  kind: 'insert-column',
  ...EDIT,
  cell: room.open('tc'),
  where: 'right',
});
const tableOp: (token: string, k: number, op: object) => Change = (token, k, op) => (room) => ({
  kind: 'table-property',
  ...EDIT,
  on: [room.open(token, k)],
  op,
});

/** Another person's pending changes in cell A1. */
const IN_CELL: Record<string, Change> = {
  words,
  paragraph: (room) => ({ kind: 'split', ...EDIT, place: room.at(4, 1) }),
  table: (room) => ({
    kind: 'insert-table',
    ...EDIT,
    place: room.at(4, 1),
    rows: 2,
    columns: 2,
    columnWidth: 1000,
  }),
  deletion: (room) => ({ kind: 'delete', ...EDIT, from: room.at(4, 0), to: room.at(4, 1) }),
  format,
  'paragraph property': centre(4),
  'row height': height(0),
};

describe('a party’s row or column deletion over another person’s pending change', () => {
  for (const [name, theirs] of Object.entries(IN_CELL)) {
    test(`over their ${name}: nested, their card decided both ways`, () => {
      refusedNested(theirs, deleteRow);
      refusedNested(theirs, deleteColumn);
    });
  }

  test('over the party’s own words: allowed, one card decided both ways', () => {
    for (const strike of [deleteRow, deleteColumn]) {
      const steps = (room: Room) => {
        expect(room.send(ANA, words(room))).toBe('accepted');
        expect(room.send(ANA, strike(room))).toBe('accepted');
      };
      expect(decisions(steps, 'S:ana-1:2.1')).toEqual(BOTH_WAYS);
    }
  });
});

describe('a party’s change in a row or a cell another person struck', () => {
  for (const [name, change] of Object.entries({ words, format, 'paragraph property': centre(4) })) {
    test(`their ${name}: nested, the deletion decided both ways`, () => {
      refusedNested(deleteRow, change);
      refusedNested(deleteColumn, change);
    });
  }

  test('a row height on the struck row: nested', () => {
    refusedNested(deleteRow, height(0));
  });
});

describe('a party’s table op on another person’s new table, row or cell', () => {
  // A cell op on a file cell writes a record on every cell of its row, their new one too, and
  // a table style on every cell: the party's card keeps them apart from the new column
  test('records their card does not hold: nested, their card decided both ways', () => {
    const middle = { op: 'setTableCellVerticalAlignment', alignment: 'center' };
    const fill = { op: 'setTableCellFill', color: { kind: 'hex', value: 'FFCC00' } };
    const style = { op: 'setTableProperties', styleId: 'TableGrid', headerRowCount: 1 };
    refusedNested(newColumn, tableOp('tc', 0, middle));
    refusedNested(newColumn, tableOp('tc', 1, fill));
    refusedNested(newColumn, tableOp('tbl', 0, style));

    // Their new table: the table's record sits beside its rows' marks, on no card of theirs
    const newTable: Change = (room) => ({
      kind: 'insert-table',
      ...EDIT,
      place: room.at(1, 0),
      rows: 1,
      columns: 2,
      columnWidth: 2000,
    });
    refusedNested(
      newTable,
      tableOp('tbl', 0, { op: 'setTableProperties', justification: 'center' })
    );
  });

  test('a change their card holds: allowed, one card decided both ways', () => {
    for (const [theirs, change] of [
      [newRow, height(1)],
      [newRow, centre(6)],
      [newColumn, centre(5)],
    ] as const) {
      const steps = (room: Room) => {
        expect(room.send(BEN, theirs(room))).toBe('accepted');
        expect(room.send(ANA, change(room))).toBe('accepted');
        expect(orderedCardOf(room.doc, 'S:ana-1:1.1')?.suggestions).toEqual([
          'S:ben-1:1.1',
          'S:ana-1:1.1',
        ]);
      };
      expect(decisions(steps, 'S:ana-1:1.1')).toEqual(BOTH_WAYS);
    }
  });
});

describe('an organiser’s suggestion in another person’s table group', () => {
  // The organiser decides cards one at a time too: a suggestion of theirs that no card holds with
  // the other person's leaves both undecidable, as a party's does
  test('one no card holds with theirs: nested, their card decided both ways', () => {
    refusedNested(words, deleteRow, OLGA);
    refusedNested(words, deleteColumn, OLGA);
    refusedNested(deleteRow, words, OLGA);
    const fill = { op: 'setTableCellFill', color: { kind: 'hex', value: 'FFCC00' } };
    refusedNested(newColumn, tableOp('tc', 1, fill), OLGA);
    const style = { op: 'setTableProperties', styleId: 'TableGrid', headerRowCount: 1 };
    refusedNested(newColumn, tableOp('tbl', 0, style), OLGA);
  });

  test('a direct edit makes no card: allowed', () => {
    const direct =
      (change: Change): Change =>
      (room) => ({ ...change(room), mode: 'edit' });
    for (const [theirs, change] of [
      [words, deleteRow],
      [deleteRow, words],
    ] as const) {
      const room = setup();
      expect(room.send(BEN, theirs(room))).toBe('accepted');
      expect(room.send(OLGA, direct(change)(room))).toBe('accepted');
    }
  });

  test('one their card holds: allowed, one card decided both ways', () => {
    const steps = (room: Room) => {
      expect(room.send(BEN, newRow(room))).toBe('accepted');
      expect(room.send(OLGA, centre(6)(room))).toBe('accepted');
    };
    expect(decisions(steps, 'S:olga-1:1.1')).toEqual(BOTH_WAYS);
  });
});
