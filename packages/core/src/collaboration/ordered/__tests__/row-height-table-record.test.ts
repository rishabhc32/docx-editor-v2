// Row heights on a table whose record the room writes again after a decision (D14, D17). Word
// keeps one `w:tblPrChange` in a table, and a height on a row with no `w:trPr` leans on it, with
// a `w:tblGridChange` beside it. The organiser rejects the first height, so a height made before
// that holds its own row record (`w:tblPrEx`, `w:tblPrExChange`); a later height gives the table
// its record again. The editor alone leaves the earlier row as it was, record and suggestion, and
// the room does too: a save reopens to the same file and cards, also when dates tie.

import { describe, expect, test } from 'bun:test';
import { readOoxmlPackage } from '../../../store/package/ooxml-package.ts';
import { serializeOoxmlPart } from '../../../store/package/ooxml-serialize.ts';
import type { OoxmlPart } from '../../../store/package/ooxml-tree.ts';
import { applyTreeOp } from '../../../store/store/tree-op-apply.ts';
import { applyOrderedChange } from '../change/apply.ts';
import { orderedCardSeen } from '../change/apply-decide.ts';
import { openOrderedWordFile } from '../client/open.ts';
import { composeOrderedPart } from '../compose/compose.ts';
import { orderedPackageBytes } from '../compose/package.ts';
import { OrderedRoom } from '../room/room.ts';
import { suggestionsOnlyPolicy } from '../room/suggestions-only.ts';
import { addressOf, BODY, opens } from './change-apply-fixture.ts';
import { checkEveryCard, checkFold, mediaStore, wordMeaning } from './fold-check.ts';
import { actor } from './room-harness.ts';
import { checkSaveAndLoad } from './sessions/session.ts';
import { docx, p, packageOf, t } from './word-fixtures.ts';

const cell = (text: string) =>
  `<w:tc><w:tcPr><w:tcW w:w="2340" w:type="dxa"/></w:tcPr>${p(t(text))}</w:tc>`;
const ROWS = ['1', '2', '3'].map((r) => `<w:tr>${cell(`A${r}`)}${cell(`B${r}`)}</w:tr>`);
const FILE = docx(
  '<w:tbl><w:tblPr><w:tblW w:w="4680" w:type="dxa"/>' +
    '<w:tblBorders><w:top w:val="single" w:sz="4" w:color="auto"/></w:tblBorders></w:tblPr>' +
    '<w:tblGrid><w:gridCol w:w="2340"/><w:gridCol w:w="2340"/></w:tblGrid>' +
    `${ROWS.join('')}</w:tbl>` +
    p(t('After.'))
);

const OLIVE = actor('Olive', 'olive-1', 'organiser');
const PARTIES = { Ana: 'ana-1', Bob: 'bob-1', Cy: 'cy-1', Dan: 'dan-1' } as const;
type Party = keyof typeof PARTIES;

/**
 * A room on the file: `send` gives the room's verdict of a change made at `minute`, `height` and
 * `direct` a party's and the organiser's row height.
 */
function roomOnFile() {
  const opened = openOrderedWordFile(FILE, { file: 1 });
  let at = 0;
  const room = new OrderedRoom({
    document: opened.document,
    applyChange: (doc, change, ctx) => void applyOrderedChange(doc, change, ctx),
    policy: suggestionsOnlyPolicy(),
    now: () => Date.UTC(2026, 9, 28, 10, at),
  });
  const doc = room.document;
  const counters = new Map<string, number>();
  const send = (who: ReturnType<typeof actor>, change: Record<string, unknown>, minute: number) => {
    const k = (counters.get(who.namespace) ?? 0) + 1;
    counters.set(who.namespace, k);
    at = minute;
    const result = room.submit(who, [{ v: 1, id: `${who.namespace}:${k}`, ...change }]);
    const refusal = result.refused[0];
    return refusal ? `${refusal.code}/${refusal.reason ?? ''}` : 'accepted';
  };
  // A press on an open item: `['tbl', 0]` the table, `['tr', n]` a row
  const press = (
    who: ReturnType<typeof actor>,
    at: [string, number],
    minute: number,
    op: unknown
  ) =>
    send(
      who,
      {
        kind: 'table-property',
        part: BODY,
        mode: who === OLIVE ? 'edit' : 'suggest',
        on: [addressOf(opens(doc, at[0])[at[1]]!)],
        op,
      },
      minute
    );
  const rowHeight = (heightTwips: number) => ({ op: 'setTableRowHeight', heightTwips });
  const height = (who: Party, row: number, minute: number, twips = 480) =>
    press(actor(who, PARTIES[who], 'party'), ['tr', row], minute, rowHeight(twips));
  const direct = (row: number, minute: number, twips: number) =>
    press(OLIVE, ['tr', row], minute, rowHeight(twips));
  const blobs = mediaStore(opened.base);
  return { doc, base: opened.base, blobs, send, press, height, direct };
}

/**
 * Bob's height on row 1 and Cy's on row 2, the organiser's reject of Bob's, then `last`'s height
 * on row 3, at `minutes`: the table holds no record until that last height. `beforeLast` is the
 * file then.
 */
function afterReject(last: Party, minutes: readonly number[] = [1, 2, 3, 4]) {
  const room = roomOnFile();
  const { doc, base, blobs, send, height } = room;
  const verdicts = [height('Bob', 0, minutes[0]!), height('Cy', 1, minutes[1]!)];
  const suggestions = orderedCardSeen(doc, 'S:bob-1:1.1');
  const decide = { kind: 'decide', cards: [{ suggestions }], status: 'rejected' };
  verdicts.push(send(OLIVE, decide, minutes[2]!));
  const beforeLast = orderedPackageBytes(doc, base, { blobs });
  verdicts.push(height(last, 2, minutes[3]!));
  return { ...room, verdicts, beforeLast };
}

/** The records of the saved table, each by name, author and minute. */
function recordsOf(bytes: Uint8Array): string[] {
  const read = readOoxmlPackage(bytes, {});
  if (!read.ok) throw new Error(read.reason);
  const xml = new TextDecoder().decode(read.package.partBytes.get('/word/document.xml'));
  return [
    ...xml.matchAll(/<w:(tblPrChange|tblGridChange|tblPrExChange|tcPrChange)\b([^>]*)>/g),
  ].map(([, name, attributes]) => {
    const author = / w:author="([^"]*)"/.exec(attributes!)?.[1];
    const minute = / w:date="[^"]*T10:(\d\d)/.exec(attributes!)?.[1];
    return author === undefined ? name! : `${name} ${author} ${minute}`;
  });
}

/** The suggestions that hold a record of row `index` or of its cells. */
function rowSuggestions(doc: ReturnType<typeof roomOnFile>['doc'], index: number): string[] {
  const row = opens(doc, 'tr')[index]!;
  const cells = opens(doc, 'tc').filter((c) => c.space.startsWith(`${row.space}.`));
  return [...new Set([row, ...cells].flatMap((item) => item.props.map((p) => p.suggestion)))];
}

/**
 * The room's file reopens to itself and its cards: a save, a reopen and a save give the same
 * file, and every card decides as the editor's decision does. The file is returned.
 */
async function checkReopens(room: ReturnType<typeof roomOnFile>, label: string, cards = true) {
  const { doc, base, blobs } = room;
  const saved = orderedPackageBytes(doc, base, { blobs });
  const again = openOrderedWordFile(saved, { file: 2 });
  const resaved = orderedPackageBytes(again.document, again.base, { blobs });
  expect(wordMeaning(resaved)).toEqual(wordMeaning(saved));
  checkSaveAndLoad(doc, label, base, { blobs });
  await checkFold(doc, base, blobs, label);
  if (cards) expect(await checkEveryCard(doc, base, blobs, label)).toBeGreaterThan(0);
  return saved;
}

/** The editor alone's form: the last height leans on the table's record, Cy's keeps its row's. */
const editorAlone = (last: Party, minute: string, cy: string) => [
  `tblPrChange ${last} ${minute}`,
  'tblGridChange',
  `tblPrExChange Cy ${cy}`,
  `tcPrChange Cy ${cy}`,
  `tcPrChange Cy ${cy}`,
  `tcPrChange ${last} ${minute}`,
  `tcPrChange ${last} ${minute}`,
];

describe('a height after the table record was rejected', () => {
  for (const last of ['Cy', 'Ana'] as const) {
    test(`${last}'s height on row 3: the save reopens to the same file and cards`, async () => {
      const room = afterReject(last);
      expect(room.verdicts).toEqual(['accepted', 'accepted', 'accepted', 'accepted']);
      const saved = await checkReopens(room, `${last}'s height`);
      expect(recordsOf(saved)).toEqual(editorAlone(last, '04', '02'));
    });
  }

  test("Cy's second height leaves her first one's records in it, and a take-back leaves them", () => {
    const { doc, blobs, base, send, beforeLast } = afterReject('Cy');
    expect([rowSuggestions(doc, 1), rowSuggestions(doc, 2)]).toEqual([
      ['S:cy-1:1.1'],
      ['S:cy-1:2.1'],
    ]);
    const cy = actor('Cy', PARTIES.Cy, 'party');
    expect(send(cy, { kind: 'retract', suggestions: ['S:cy-1:2.1'] }, 5)).toBe('accepted');
    const taken = orderedPackageBytes(doc, base, { blobs });
    expect(wordMeaning(taken)).toEqual(wordMeaning(beforeLast));
  });
});

// A room's dates are to the second, and many changes share one; Word's are to the minute. The
// order of the room's changes and of a file's form tells which height came first, not the dates.
describe('a height at the same second as the table record', () => {
  for (const last of ['Cy', 'Ana'] as const) {
    test(`every change at one minute, ${last}'s last: Cy's earlier height keeps its row record`, async () => {
      const room = afterReject(last, [1, 1, 1, 1]);
      expect(room.verdicts).toEqual(['accepted', 'accepted', 'accepted', 'accepted']);
      const saved = await checkReopens(room, `one minute, ${last}`);
      expect(recordsOf(saved)).toEqual(editorAlone(last, '01', '01'));
      expect([rowSuggestions(room.doc, 1), rowSuggestions(room.doc, 2)]).toEqual([
        ['S:cy-1:1.1'],
        [`S:${PARTIES[last]}:${last === 'Cy' ? 2 : 1}.1`],
      ]);
    });
  }

  test("Cy's earlier height at the table record's minute keeps its row record", async () => {
    const room = afterReject('Ana', [1, 2, 2, 2]);
    expect(room.verdicts).toEqual(['accepted', 'accepted', 'accepted', 'accepted']);
    const saved = await checkReopens(room, 'earlier tie');
    expect(recordsOf(saved)).toEqual(editorAlone('Ana', '02', '02'));
    expect([rowSuggestions(room.doc, 1), rowSuggestions(room.doc, 2)]).toEqual([
      ['S:cy-1:1.1'],
      ['S:ana-1:1.1'],
    ]);
  });

  // The editor alone leans Dan's later height on Ana's record, also at Ana's minute
  for (const [name, minute] of [
    ['at', 4],
    ['after', 5],
  ] as const) {
    test(`Dan's later height ${name} the table record's minute leans on the table record`, async () => {
      const room = afterReject('Ana');
      expect(room.height('Dan', 0, minute)).toBe('accepted');
      const saved = await checkReopens(room, `Dan ${name}`);
      // Bob's rejected records stay in his suggestion
      expect([0, 1, 2].map((row) => rowSuggestions(room.doc, row))).toEqual([
        ['S:bob-1:1.1', 'S:dan-1:1.1'],
        ['S:cy-1:1.1'],
        ['S:ana-1:1.1'],
      ]);
      expect(recordsOf(saved)).toEqual([
        'tblPrChange Ana 04',
        'tblGridChange',
        `tcPrChange Dan 0${minute}`,
        `tcPrChange Dan 0${minute}`,
        'tblPrExChange Cy 02',
        'tcPrChange Cy 02',
        'tcPrChange Cy 02',
        'tcPrChange Ana 04',
        'tcPrChange Ana 04',
      ]);
    });
  }
});

/** The heights of the saved table's rows, `-` for a row with none. */
function heightsOf(bytes: Uint8Array): string[] {
  const read = readOoxmlPackage(bytes, {});
  if (!read.ok) throw new Error(read.reason);
  const xml = new TextDecoder().decode(read.package.partBytes.get('/word/document.xml'));
  return [...xml.matchAll(/<w:tr>.*?<\/w:tr>/g)].map(
    ([row]) => /<w:trHeight [^>]*w:val="(\d+)"/.exec(row)?.[1] ?? '-'
  );
}

// Cy's first height holds its own row record beside the table record of her second. A press on
// its row again leaves it where the editor alone leaves it (`client/editor-row-height-reopen`).
describe('a height on its own row record pressed again', () => {
  test("Cy's own press keeps the row record and its date, and a take-back undoes it", async () => {
    const room = afterReject('Cy');
    const before = orderedPackageBytes(room.doc, room.base, { blobs: room.blobs });
    expect(room.height('Cy', 1, 5, 720)).toBe('accepted');
    const saved = await checkReopens(room, "Cy's press again");
    expect(heightsOf(saved)).toEqual(['-', '720', '480']);

    // The press takes the row's records over, under the date of the change it joins, as the
    // engine keeps the joined record's `w:date`
    expect([0, 1, 2].map((row) => rowSuggestions(room.doc, row))).toEqual([
      ['S:bob-1:1.1'],
      ['S:cy-1:3.1'],
      ['S:cy-1:2.1'],
    ]);
    expect(recordsOf(saved)).toEqual(editorAlone('Cy', '04', '02'));
    const cy = actor('Cy', PARTIES.Cy, 'party');
    expect(room.send(cy, { kind: 'retract', suggestions: ['S:cy-1:3.1'] }, 6)).toBe('accepted');
    const taken = orderedPackageBytes(room.doc, room.base, { blobs: room.blobs });
    expect(wordMeaning(taken)).toEqual(wordMeaning(before));
  });

  // Word keeps one record: the organiser's direct height shows at once, and goes with a reject
  // of the height it was made over, as the engine's reject takes the row's height away
  for (const [action, height] of [
    ['accepted', '720'],
    ['rejected', '-'],
  ] as const)
    test(`the organiser's direct press, then Cy's card ${action}`, async () => {
      const room = afterReject('Cy');
      expect(room.direct(1, 5, 720)).toBe('accepted');
      const saved = await checkReopens(room, 'direct press');
      expect(heightsOf(saved)).toEqual(['-', '720', '480']);
      const suggestions = orderedCardSeen(room.doc, 'S:cy-1:1.1');
      const card = { kind: 'decide', cards: [{ suggestions }], status: action };
      expect(room.send(OLIVE, card, 6)).toBe('accepted');
      const decided = await checkReopens(room, `direct press, ${action}`, false);
      expect(heightsOf(decided)).toEqual(['-', height, '480']);
      expect(recordsOf(decided)).toEqual([
        'tblPrChange Cy 04',
        'tblGridChange',
        'tcPrChange Cy 04',
        'tcPrChange Cy 04',
      ]);
    });

  test("Ana's press is the engine's refusal: another person's height is pending on the row", () => {
    const room = afterReject('Cy');
    expect(room.height('Ana', 1, 5, 720)).toBe('apply-refused/engine-refused');
  });
});

/** A part's table, with no ids or dates. */
function tableOf(part: OoxmlPart): string {
  const xml = serializeOoxmlPart(part);
  return xml
    .slice(xml.indexOf('<w:tbl>'), xml.indexOf('</w:tbl>'))
    .replace(/ w:(?:id|date)="[^"]*"| w14:\w+="[^"]*"/g, '');
}

/** The room's table as the engine's Reject All leaves it. */
function rejectedTable(doc: ReturnType<typeof roomOnFile>['doc']): string {
  const result = applyTreeOp(composeOrderedPart(doc, BODY).part, { op: 'rejectAllRevisions' });
  if (!result.ok) {
    throw new Error(result.reason);
  }

  return tableOf(result.part);
}

// Ana's height after her own pending table alignment joins its card, as the engine joins it
// (`ownRowDecision`). Its row's own anchor leaves the alignment to the table's record, so the
// engine's reject of the room's file gives the row back as it was: no height, no alignment.
describe("a height after its author's own table alignment", () => {
  const ana = actor('Ana', PARTIES.Ana, 'party');
  function aligned() {
    const room = roomOnFile();
    const align = { op: 'setTableProperties', justification: 'center' };
    const verdicts = [room.press(ana, ['tbl', 0], 1, align)];
    const afterAlignment = orderedPackageBytes(room.doc, room.base, { blobs: room.blobs });
    verdicts.push(room.height('Ana', 1, 2));
    expect(verdicts).toEqual(['accepted', 'accepted']);
    return { ...room, afterAlignment };
  }

  test("the save reopens to the same file and cards, and the engine's reject undoes both", async () => {
    const room = aligned();
    const saved = await checkReopens(room, 'own alignment');
    expect(heightsOf(saved)).toEqual(['-', '480', '-']);
    expect(rejectedTable(room.doc)).toBe(tableOf(composeOrderedPart(roomOnFile().doc, BODY).part));
  });

  for (const [status, table] of [
    ['accepted', '<w:jc w:val="center"/>'],
    ['rejected', ''],
  ] as const)
    test(`the organiser's decision of the card, ${status}`, async () => {
      const room = aligned();
      const suggestions = orderedCardSeen(room.doc, 'S:ana-1:2.1');
      const decide = { kind: 'decide', cards: [{ suggestions }], status };
      expect(room.send(OLIVE, decide, 3)).toBe('accepted');
      const decided = await checkReopens(room, `own alignment ${status}`, false);
      expect(heightsOf(decided)).toEqual(['-', status === 'accepted' ? '480' : '-', '-']);
      const xml = new TextDecoder().decode(packageOf(decided).partBytes.get(BODY));
      expect(xml).not.toContain('<w:tblPrEx');
      expect(xml.match(/<w:jc w:val="center"\/>/)?.[0] ?? '').toBe(table);
    });

  test("Ana's take-back gives the file after her alignment", () => {
    const room = aligned();
    expect(room.send(ana, { kind: 'retract', suggestions: ['S:ana-1:2.1'] }, 3)).toBe('accepted');
    const taken = orderedPackageBytes(room.doc, room.base, { blobs: room.blobs });
    expect(wordMeaning(taken)).toEqual(wordMeaning(room.afterAlignment));
  });
});

/** The `w:id` of each record `name` in the saved file. */
function recordIds(bytes: Uint8Array, name: string): string[] {
  const read = readOoxmlPackage(bytes, {});
  if (!read.ok) throw new Error(read.reason);
  const xml = new TextDecoder().decode(read.package.partBytes.get('/word/document.xml'));
  const pattern = new RegExp(`<w:${name}\\b[^>]*\\bw:id="([^"]*)"`, 'g');
  return [...xml.matchAll(pattern)].map(([, id]) => id!);
}

// A column's lent widths have no change record, so the engine's write joins none of them
// (`ownRowDecision` reads a cell's `w:tcPrChange`). A later height of the column's author leans on
// the table's record and leaves the first height's records as they were: the grid record keeps
// the table record's `w:id` live and after a save and a reopen.
describe("heights in a row of the same party's new column", () => {
  function columnThenHeights() {
    const room = roomOnFile();
    const cy = actor('Cy', PARTIES.Cy, 'party');
    const column = {
      kind: 'insert-column',
      part: BODY,
      mode: 'suggest',
      cell: addressOf(opens(room.doc, 'tc')[0]!),
      where: 'left',
    };
    const verdicts = [room.send(cy, column, 1), room.height('Cy', 2, 2)];
    const beforeLast = orderedPackageBytes(room.doc, room.base, { blobs: room.blobs });
    verdicts.push(room.height('Cy', 1, 3));
    return { ...room, verdicts, beforeLast };
  }

  test("the grid record keeps the table record's id, and each height its own records", async () => {
    const room = columnThenHeights();
    expect(room.verdicts).toEqual(['accepted', 'accepted', 'accepted']);
    const saved = await checkReopens(room, 'column then heights');
    expect(recordIds(saved, 'tblGridChange')).toEqual(recordIds(saved, 'tblPrChange'));
    expect([1, 2].map((row) => rowSuggestions(room.doc, row))).toEqual([
      ['S:cy-1:3.1', 'S:cy-1:1.1'],
      ['S:cy-1:2.1', 'S:cy-1:1.1'],
    ]);

    // Each height keeps its own date, not the column's
    expect(recordsOf(saved)).toEqual([
      'tblPrChange Cy 02',
      'tblGridChange',
      'tcPrChange Cy 03',
      'tcPrChange Cy 03',
      'tcPrChange Cy 03',
      'tcPrChange Cy 02',
      'tcPrChange Cy 02',
      'tcPrChange Cy 02',
    ]);
  });

  test("Cy's take-back of the second height gives the file before it", () => {
    const room = columnThenHeights();
    const cy = actor('Cy', PARTIES.Cy, 'party');
    expect(room.send(cy, { kind: 'retract', suggestions: ['S:cy-1:3.1'] }, 4)).toBe('accepted');
    const taken = orderedPackageBytes(room.doc, room.base, { blobs: room.blobs });
    expect(wordMeaning(taken)).toEqual(wordMeaning(room.beforeLast));
  });
});
