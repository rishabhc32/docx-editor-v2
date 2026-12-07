// Edits in the text box of an object that a pending suggestion holds. A text box's content is
// inside its object's run, so a party's words typed or struck in the text box of an object
// another person struck (a deletion, or a move's source) go inside their `w:del` or
// `w:moveFrom`, and an accept of it takes them away undecided, with their card. Such an edit is
// nested, the mirror of a party's deletion of an object whose text box shows another person's
// words (`move-text-box-suggestion.test.ts`). A format or a paragraph change there passes, as in
// that order, except in a move's source: the engine decides a record inside `w:moveFrom` with
// the move, and no card holds both, so it is nested too. The mover's own words in the moved
// copy's text box are the move's or the suggestion they join (found by a host's full run, where
// today's check could not take them back: it reads a text box's revisions with no part).

import { describe, expect, test } from 'bun:test';
import { reviewItemKey } from '../../../store/store/review-items.ts';
import { revisionItemsOf } from '../../../store/store/review-reads.ts';
import { planRevisionBatch } from '../../../store/store/revision-batch.ts';
import { serializeOoxmlPart } from '../../../store/package/ooxml-tree.ts';
import { applyOrderedChange } from '../change/apply.ts';
import { orderedIdMinter } from '../change/ids.ts';
import { openOrderedWordFile } from '../client/open.ts';
import { composeOrderedPart, orderedViewParagraph } from '../compose/compose.ts';
import { orderedPlaceAt } from '../edits/places.ts';
import { isTextBoxStoryName } from '../model/text-boxes.ts';
import type { OrderedDocument } from '../model/types.ts';
import { takeBack, withUndoRecord } from '../model/undo-record.ts';
import { OrderedRoom } from '../room/room.ts';
import { suggestionsOnlyPolicy } from '../room/suggestions-only.ts';
import { at, BODY, EDIT, markOf } from './change-apply-fixture.ts';
import { checkEveryCard, checkFold, mediaStore } from './fold-check.ts';
import { actor } from './room-harness.ts';
import { bodyOf, docx, MATRIX_EXTRAS, MATRIX_ITEMS, p, t, V } from './word-fixtures.ts';

const BOX_ITEM = MATRIX_ITEMS.find((item) => item.key === 'textbox');
if (!BOX_ITEM) {
  throw new Error('no text box item');
}

/** "Before the item." / "Alpha ￼ Omega." (a text box saying "Box text") / "After the item." */
const FILE = docx(bodyOf(BOX_ITEM), MATRIX_EXTRAS);

/** A VML text box run holding `content`. */
const vmlBox = (content: string) =>
  `<w:r><w:pict><v:shape xmlns:v="${V}" style="width:72pt;height:36pt"><v:textbox>` +
  `<w:txbxContent>${content}</w:txbxContent></v:textbox></v:shape></w:pict></w:r>`;

/** "Alpha ￼ Omega.", a text box saying "Outer ￼ end", whose object is a text box saying "Inner". */
const NESTED_FILE = docx(
  p(t('Alpha ') + vmlBox(p(t('Outer ') + vmlBox(p(t('Inner'))) + t(' end'))) + t(' Omega.')),
  MATRIX_EXTRAS
);

const BOB = actor('Bob', 'bob-1', 'party');
const CY = actor('Cy', 'cy-1', 'party');
const OLGA = actor('Olga', 'olga-1', 'organiser');

function roomOn(file = FILE) {
  let tick = 0;
  const { document, base } = openOrderedWordFile(file, { file: 1 });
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

type Room = ReturnType<typeof roomOn>;

const boxesOf = (doc: OrderedDocument) => [...doc.stories.keys()].filter(isTextBoxStoryName);

const inBox = (doc: OrderedDocument, box: string, n: number) => {
  const view = orderedViewParagraph(doc, box, 0);
  if (!view) {
    throw new Error(`no paragraph in ${box}`);
  }

  return orderedPlaceAt(view, n);
};

const body = (doc: OrderedDocument) => serializeOoxmlPart(composeOrderedPart(doc, BODY).part);

/** Why the engine's plan of these authors' revisions alone skips any, on accept or reject. */
function skipsOf(doc: OrderedDocument, authors: readonly string[]): string[] {
  const part = composeOrderedPart(doc, BODY).part;
  const keys = revisionItemsOf(part)
    .filter((item) => authors.includes(item.author))
    .map(reviewItemKey);
  const reasons = (['accept', 'reject'] as const).flatMap((action) =>
    planRevisionBatch(part, action, keys).result.skipped.map((skip) => skip.reason)
  );
  return [...new Set(reasons)];
}

/** The object, "￼" in "Alpha ￼ Omega.". */
const objectOf = (doc: OrderedDocument) => ({ ...EDIT, from: at(doc, 1, 6), to: at(doc, 1, 7) });

/** Cy's move of the object to the start of "After the item.". */
const moveOf = (doc: OrderedDocument) => ({ kind: 'move', ...objectOf(doc), place: at(doc, 2, 0) });

/** Cy's pending suggestion that holds the object, with the text box an edit goes in. */
const HOLDERS: Record<string, (r: Room) => string> = {
  deletion: (r) => {
    expect(r.send(CY, { kind: 'delete', ...objectOf(r.doc) })).toBe('accepted');
    return boxesOf(r.doc)[0] ?? '';
  },
  'move source': (r) => {
    expect(r.send(CY, moveOf(r.doc))).toBe('accepted');
    return boxesOf(r.doc)[0] ?? '';
  },
};

const edit = (box: string) => ({ part: box, mode: 'suggest' }) as const;

/** An edit of each kind in the text box's paragraph ("Box text"). */
const EDITS: Record<string, (doc: OrderedDocument, box: string) => object> = {
  typing: (doc, box) => ({ kind: 'insert', ...edit(box), place: inBox(doc, box, 3), text: ' new' }),
  deletion: (doc, box) => ({
    kind: 'delete',
    ...edit(box),
    from: inBox(doc, box, 0),
    to: inBox(doc, box, 3),
  }),
  enter: (doc, box) => ({ kind: 'split', ...edit(box), place: inBox(doc, box, 3) }),
  tab: (doc, box) => ({ kind: 'insert-tab', ...edit(box), place: inBox(doc, box, 3) }),
  paste: (doc, box) => ({
    kind: 'insert-fragment',
    ...edit(box),
    place: inBox(doc, box, 3),
    blocks: [{ e: 'w:p', c: [{ e: 'w:r', c: [{ e: 'w:t', c: ['Pasted.'] }] }] }],
    whole: true,
  }),
  format: (doc, box) => ({
    kind: 'format',
    ...edit(box),
    from: inBox(doc, box, 0),
    to: inBox(doc, box, 3),
    properties: [{ localName: 'b' }],
  }),
  'mark format': (doc, box) => ({
    kind: 'mark-format',
    ...edit(box),
    marks: [markOf(doc, 0, box)],
    properties: [{ localName: 'b' }],
  }),
  centred: (doc, box) => ({
    kind: 'paragraph-property',
    ...edit(box),
    marks: [markOf(doc, 0, box)],
    properties: [{ localName: 'jc', attributes: { val: 'center' } }],
  }),
};

describe("edits in the text box of an object another person's pending suggestion holds", () => {
  test("a party's words typed or struck there are nested; the striker's own pass", () => {
    const records = new Set(['format', 'mark format', 'centred']);
    const expected = (holder: string, kind: string) =>
      records.has(kind) && holder !== 'move source' ? 'accepted' : 'policy-nested/nested';
    for (const [holder, hold] of Object.entries(HOLDERS)) {
      for (const [kind, make] of Object.entries(EDITS)) {
        const r = roomOn();
        const box = hold(r);
        const before = body(r.doc);
        const verdict = r.send(BOB, make(r.doc, box));
        expect([holder, kind, verdict]).toEqual([holder, kind, expected(holder, kind)]);
        if (verdict !== 'accepted') {
          expect([holder, kind, body(r.doc)]).toEqual([holder, kind, before]);
        }

        const own = roomOn();
        const ownBox = hold(own);
        expect([holder, kind, own.send(CY, make(own.doc, ownBox))]).toEqual([
          holder,
          kind,
          'accepted',
        ]);
      }
    }
  });

  test("a party's join there is nested too", () => {
    for (const hold of Object.values(HOLDERS)) {
      const r = roomOn();
      const box = hold(r);
      expect(
        r.send(OLGA, { kind: 'split', part: box, mode: 'edit', place: inBox(r.doc, box, 4) })
      ).toBe('accepted');
      expect(r.send(BOB, { kind: 'join', ...edit(box), mark: markOf(r.doc, 0, box) })).toBe(
        'policy-nested/nested'
      );
    }
  });

  test('a text box in a text box is one unit of the outer story; a strike of it is nested', () => {
    for (const [who, expected] of [
      [BOB, 'policy-nested/nested'],
      [CY, 'accepted'],
    ] as const) {
      const r = roomOn(NESTED_FILE);
      const [outer = '', ...inner] = boxesOf(r.doc);
      expect(inner).toEqual([]);
      expect(
        r.send(CY, { kind: 'delete', ...EDIT, from: at(r.doc, 0, 6), to: at(r.doc, 0, 7) })
      ).toBe('accepted');
      const inside = { kind: 'delete', ...edit(outer), from: inBox(r.doc, outer, 6) };
      expect(r.send(who, { ...inside, to: inBox(r.doc, outer, 7) })).toBe(expected);
    }
  });

  test('a record in a struck object: every card decidable both ways, as the engine', async () => {
    for (const kind of ['format', 'mark format', 'centred']) {
      const r = roomOn();
      const box = HOLDERS.deletion?.(r) ?? '';
      expect(r.send(BOB, EDITS[kind]?.(r.doc, box) ?? {})).toBe('accepted');
      await checkFold(r.doc, r.base, mediaStore(r.base), kind);
      expect(await checkEveryCard(r.doc, r.base, mediaStore(r.base), kind)).toBe(2);

      // A record under a `w:del` is decided apart from it, in the editor alone too
      expect([kind, skipsOf(r.doc, ['Bob']), skipsOf(r.doc, ['Cy'])]).toEqual([kind, [], []]);
    }
  });

  test("the engine decides a record in a moved object's text box with the move", async () => {
    for (const kind of ['format', 'mark format', 'centred']) {
      // In the source, no card holds both: the organiser could decide neither in the Word file.
      // The room refuses it, so the change applies here without the room
      const source = roomOn();
      const box = HOLDERS['move source']?.(source) ?? '';
      const change = { v: 1, id: 'bob-1:9', ...EDITS[kind]?.(source.doc, box) };
      withUndoRecord(source.doc, () =>
        applyOrderedChange(source.doc, change as never, {
          person: BOB.person,
          date: '2026-10-30T01:00:00Z',
          ids: orderedIdMinter(change.id),
        })
      );
      const tied = ['incomplete-group'];
      expect([kind, skipsOf(source.doc, ['Bob']), skipsOf(source.doc, ['Cy'])]).toEqual([
        kind,
        tied,
        tied,
      ]);

      // In the copy, the record joins the card of the move that inserted the copy's words
      const copy = roomOn();
      expect(copy.send(CY, moveOf(copy.doc))).toBe('accepted');
      const copied = boxesOf(copy.doc).at(-1) ?? '';
      expect(copy.send(BOB, EDITS[kind]?.(copy.doc, copied) ?? {})).toBe('accepted');
      expect([kind, skipsOf(copy.doc, ['Bob', 'Cy'])]).toEqual([kind, []]);
      expect(await checkEveryCard(copy.doc, copy.base, mediaStore(copy.base), kind)).toBe(1);
    }
  });

  test("the mover's words in the moved copy's box: decidable, taken back exactly", async () => {
    const r = roomOn();
    expect(
      r.send(CY, { kind: 'delete', ...EDIT, from: at(r.doc, 0, 0), to: at(r.doc, 0, 7) })
    ).toBe('accepted');
    const [struck = ''] = [...r.doc.suggestions.keys()];
    expect(r.send(CY, moveOf(r.doc))).toBe('accepted');
    const copy = boxesOf(r.doc).at(-1) ?? '';
    const before = body(r.doc);
    const typing = {
      kind: 'insert',
      ...edit(copy),
      place: inBox(r.doc, copy, 3),
      text: ' new',
      into: struck,
    };

    // The change's own take-back gives the file before
    const { record } = withUndoRecord(r.doc, () =>
      applyOrderedChange(r.doc, { v: 1, id: 'cy-1:9', ...typing } as never, {
        person: CY.person,
        date: '2026-10-30T01:00:00Z',
        ids: orderedIdMinter('cy-1:9'),
      })
    );
    takeBack(r.doc, record);
    expect(body(r.doc)).toBe(before);

    expect(r.send(CY, typing)).toBe('accepted');
    expect(body(r.doc)).toMatch(/<w:moveTo [^>]*>.*<w:txbxContent>.*<w:ins [^>]*w:author="Cy"/);
    await checkFold(r.doc, r.base, mediaStore(r.base), 'typing in the copy');

    // The engine's plan groups the words in the copy with the move that holds them, so the
    // suggestion they joined is on the move's card (join 5), and it takes them back together
    expect(await checkEveryCard(r.doc, r.base, mediaStore(r.base), 'typing in the copy')).toBe(1);
    expect(skipsOf(r.doc, ['Cy'])).toEqual([]);
  });
});
