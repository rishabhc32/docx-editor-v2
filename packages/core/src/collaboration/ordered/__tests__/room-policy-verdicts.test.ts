// The suggestions-only policy against the host's earlier check (task 5.3): the verdicts the
// multi-party acceptance pass compared with that check, one rule each. The room judges where a
// change's words land, a control value by the words it strikes, a caret by the Word run it
// would split, and a property change on a struck paragraph mark as beside the deletion.

import { describe, expect, test } from 'bun:test';
import { applyOrderedChange } from '../change/apply.ts';
import { orderedCardOf } from '../card-of.ts';
import { serializeOoxmlPart } from '../../../store/package/ooxml-tree.ts';
import { composeOrderedPart, orderedViewParagraph } from '../compose/compose.ts';
import type { OrderedReplacedFormat } from '../edits/context.ts';
import { orderedPlaceAt, type OrderedPlace } from '../edits/places.ts';
import { OrderedRoom } from '../room/room.ts';
import { suggestionsOnlyPolicy } from '../room/suggestions-only.ts';
import type { OrderedDocument } from '../model/types.ts';
import { loadOrderedPackage } from '../load/load.ts';
import { BODY, load, opens, addressOf } from './change-apply-fixture.ts';
import { actor } from './room-harness.ts';
import { docx, p, packageOf, t } from './word-fixtures.ts';

const OLGA = actor('Olga', 'olga-1', 'organiser');
const ANA = actor('Ana', 'ana-1', 'party');
const BEN = actor('Ben', 'ben-1', 'party');
const OTTO = actor('Otto', 'otto-1', 'organiser');
const EDIT = { part: BODY, mode: 'suggest' } as const;

/** A room on the change apply fixture: paragraph 0 reads "The fee is 100 USD.", 2 holds a control. */
function setup(document: OrderedDocument = load()) {
  const replaced: OrderedReplacedFormat[] = [];
  let tick = 0;
  const room = new OrderedRoom({
    document,
    applyChange: (doc, change, ctx) => {
      replaced.push(...applyOrderedChange(doc, change, ctx).replaced);
    },
    policy: suggestionsOnlyPolicy(),
    now: () => Date.UTC(2026, 9, 28) + 1000 * tick++,
  });
  const counters = new Map<string, number>();
  const send = (who: typeof ANA, change: Record<string, unknown>) => {
    const k = (counters.get(who.namespace) ?? 0) + 1;
    counters.set(who.namespace, k);
    const result = room.submit(who, [{ v: 1, id: `${who.namespace}:${k}`, ...change }]);
    const refusal = result.refused[0];
    return refusal ? `${refusal.code}${refusal.reason ? `/${refusal.reason}` : ''}` : 'accepted';
  };
  const doc = room.document;
  /** The place before the n-th character of shown paragraph `index`, now. */
  const at = (index: number, n: number): OrderedPlace => {
    const view = orderedViewParagraph(doc, BODY, index);
    if (!view) throw new Error(`no paragraph ${index}`);
    return orderedPlaceAt(view, n);
  };
  const markOf = (index: number): OrderedPlace => {
    const view = orderedViewParagraph(doc, BODY, index);
    if (!view) throw new Error(`no paragraph ${index}`);
    return { space: view.mark.space, offset: view.mark.offset };
  };
  const textOf = (index: number) =>
    orderedViewParagraph(doc, BODY, index)
      ?.chars.map((c) => c.ch)
      .join('');
  return { room, doc, send, at, markOf, textOf, replaced };
}

/** The text of paragraph 0 with each unit's suggestion: what lands where. */
function labelled(doc: OrderedDocument): string {
  const view = orderedViewParagraph(doc, BODY, 0);
  return (view?.chars ?? [])
    .map((c) => (c.item.by === null ? c.ch : `[${c.ch}:${c.item.by.split(':')[1]}]`))
    .join('');
}

describe('the policy and today’s check', () => {
  // Today's check reads no cards: Ben's run between Ana's `w:del` and `w:ins` is taken back
  // alone and leaves the file as it was (allowed)
  test('typing between another person’s deletion and their insertion is beside both', () => {
    const { doc, send, at } = setup();
    // Ana replaces "100" with "200": a deletion next to her insertion, one review card
    expect(send(ANA, { kind: 'delete', ...EDIT, from: at(0, 11), to: at(0, 14) })).toBe('accepted');
    expect(send(ANA, { kind: 'insert', ...EDIT, place: at(0, 14), text: '200' })).toBe('accepted');
    expect(orderedCardOf(doc, 'S:ana-1:1.1')?.suggestions).toEqual(['S:ana-1:1.1', 'S:ana-1:2.1']);
    // Between the two: Ben's own words, and Ana's deletion and insertion are two cards now
    expect(send(BEN, { kind: 'insert', ...EDIT, place: at(0, 14), text: 'x' })).toBe('accepted');
    expect(orderedCardOf(doc, 'S:ana-1:1.1')?.suggestions).toEqual(['S:ana-1:1.1']);
    expect(orderedCardOf(doc, 'S:ben-1:1.1')?.suggestions).toEqual(['S:ben-1:1.1']);
    // Inside Ana's new "200" the words would split her run: inside her insertion
    expect(send(BEN, { kind: 'insert', ...EDIT, place: at(0, 16), text: 'y' })).toBe(
      'policy-nested/nested'
    );
    // Ana may type in her own replacement, and the organiser anywhere
    expect(send(ANA, { kind: 'insert', ...EDIT, place: at(0, 16), text: 'z' })).toBe('accepted');
    expect(send(OLGA, { kind: 'insert', ...EDIT, place: at(0, 16), text: 'o' })).toBe('accepted');
  });

  // Words their author took back are in no Word file: a place Ben's page held in them is judged
  // by the shown words around it, where the engine types his run
  test('typing at a place in words their author took back is judged by the words around it', () => {
    const { doc, send, at } = setup();
    expect(send(ANA, { kind: 'insert', ...EDIT, place: at(0, 4), text: 'new old ' })).toBe(
      'accepted'
    );
    const inOld = at(0, 9);
    expect(send(ANA, { kind: 'delete', ...EDIT, from: at(0, 8), to: at(0, 12) })).toBe('accepted');
    // Past the end of her "new ", before the file's "fee": beside her insertion
    expect(send(BEN, { kind: 'insert', ...EDIT, place: inOld, text: 'x' })).toBe('accepted');
    expect(labelled(doc)).toBe('The [n:ana-1][e:ana-1][w:ana-1][ :ana-1][x:ben-1]fee is 100 USD.');

    // Between two words of hers that show, it would split her run: inside her insertion
    expect(send(ANA, { kind: 'insert', ...EDIT, place: at(0, 4), text: 'one two three ' })).toBe(
      'accepted'
    );
    const inTwo = at(0, 9);
    expect(send(ANA, { kind: 'delete', ...EDIT, from: at(0, 8), to: at(0, 12) })).toBe('accepted');
    expect(send(BEN, { kind: 'insert', ...EDIT, place: inTwo, text: 'y' })).toBe(
      'policy-nested/nested'
    );
  });

  test('two cards side by side are not one card', () => {
    const { send, at } = setup();
    // Ana strikes "The" and Ben strikes "fee": two people, two cards
    expect(send(ANA, { kind: 'delete', ...EDIT, from: at(0, 0), to: at(0, 3) })).toBe('accepted');
    expect(send(BEN, { kind: 'delete', ...EDIT, from: at(0, 4), to: at(0, 7) })).toBe('accepted');
    // Ana's two deletions, separated by a space only Ben struck, are her two cards
    expect(send(ANA, { kind: 'delete', ...EDIT, from: at(0, 8), to: at(0, 10) })).toBe('accepted');
    expect(send(BEN, { kind: 'insert', ...EDIT, place: at(0, 8), text: 'q' })).toBe('accepted');
  });

  test('typing in struck text is judged where the words land, past it', () => {
    const { doc, send, at } = setup();
    // Ana inserts "new ", and the organiser strikes all of it
    expect(send(ANA, { kind: 'insert', ...EDIT, place: at(0, 4), text: 'new ' })).toBe('accepted');
    expect(send(OLGA, { kind: 'delete', ...EDIT, from: at(0, 4), to: at(0, 8) })).toBe('accepted');
    // Ben's caret is inside Ana's struck words; his words go after them, outside her insertion
    expect(send(BEN, { kind: 'insert', ...EDIT, place: at(0, 5), text: 'X' })).toBe('accepted');
    expect(labelled(doc)).toBe('The [n:ana-1][e:ana-1][w:ana-1][ :ana-1][X:ben-1]fee is 100 USD.');
  });

  test('struck text that ends inside another person’s insertion still puts the words in it', () => {
    const { send, at } = setup();
    expect(send(ANA, { kind: 'insert', ...EDIT, place: at(0, 4), text: 'abcd' })).toBe('accepted');
    // The organiser strikes "ab" of Ana's "abcd"
    expect(send(OLGA, { kind: 'delete', ...EDIT, from: at(0, 4), to: at(0, 6) })).toBe('accepted');
    expect(send(BEN, { kind: 'insert', ...EDIT, place: at(0, 5), text: 'X' })).toBe(
      'policy-nested/nested'
    );
  });

  // Today: Word nests the new run in the `w:sdt` or `w:hyperlink` that Ben's `w:ins` holds, so
  // taking back Ana's words alone does not give Ben's container back as it was. Whatever the
  // words around the caret are: Ben's other suggestion (r5 s25-long:387), or words a decision
  // accepted (r4 s2-short:1923). Past the container's end and at its start her words sit beside it
  const CONTAINERS = [
    {
      name: 'control',
      // "fee" struck, and a copy of it in Ben's new control at 7
      make: [{ kind: 'wrap-control', from: 4, to: 7, control: { type: 'date' } }],
      xy: 8,
      edges: [12, 7],
    },
    {
      name: 'link',
      // A suggested link holds its suggestion's own words: "abcd" at 4
      make: [
        { kind: 'insert', place: 4, text: 'abcd' },
        { kind: 'insert-link', from: 4, to: 8, href: 'https://example.com/' },
      ],
      xy: 6,
      edges: [10, 4],
    },
  ] as const;
  for (const { name, make, xy, edges } of CONTAINERS) {
    test(`typing in another person’s new ${name} around other words is inside it`, () => {
      const { doc, send, at } = setup();
      const places = (change: Record<string, unknown>) =>
        Object.fromEntries(
          Object.entries(change).map(([k, v]) => [k, typeof v === 'number' ? at(0, v) : v])
        );

      // Ben strikes "USD", makes the container, and adds "XY" in it to his deletion
      expect(send(BEN, { kind: 'delete', ...EDIT, from: at(0, 15), to: at(0, 18) })).toBe(
        'accepted'
      );
      for (const change of make) {
        expect(send(BEN, { ...EDIT, ...places(change) })).toBe('accepted');
      }

      expect(
        send(BEN, { kind: 'insert', ...EDIT, place: at(0, xy), text: 'XY', into: 'S:ben-1:1.1' })
      ).toBe('accepted');
      const typed = (n: number) =>
        send(ANA, { kind: 'insert', ...EDIT, place: at(0, n), text: 'a' });

      // Between Ben's container's words and "XY", and inside "XY" once accepted
      expect(typed(xy)).toBe('policy-nested/nested');
      const card = orderedCardOf(doc, 'S:ben-1:1.1')?.suggestions ?? [];
      expect(card).toEqual(['S:ben-1:1.1']);
      const seen = card.map((id) => ({
        suggestion: id,
        version: doc.suggestions.get(id)?.version,
      }));
      expect(
        send(OLGA, { kind: 'decide', cards: [{ suggestions: seen }], status: 'accepted' })
      ).toBe('accepted');
      expect(typed(xy + 1)).toBe('policy-nested/nested');

      // Past its end and at its start the engine types beside it (r7 quick-short:273)
      const [end, start] = edges;
      expect({ end: typed(end), start: typed(start) }).toEqual({
        end: 'accepted',
        start: 'accepted',
      });
    });
  }

  // Today: at a link's or a control's start the engine puts the new items beside it, so the host's
  // check finds Ana's `w:ins` next to Ben's container (r7 quick-short:273)
  test('every edit at the start of another person’s new link is beside it', () => {
    const { doc, send, at, textOf } = setup();
    const first = () =>
      orderedViewParagraph(doc, BODY, 0)?.chars.findIndex((c) => c.containers !== '') ?? -1;
    const start = () => ({ ...EDIT, place: at(0, first()) });

    // The organiser strikes "fee", and Ben types "abcd" after it and links them
    expect(send(OLGA, { kind: 'delete', ...EDIT, from: at(0, 4), to: at(0, 7) })).toBe('accepted');
    expect(send(BEN, { kind: 'insert', ...EDIT, place: at(0, 7), text: 'abcd' })).toBe('accepted');
    expect(
      send(BEN, {
        kind: 'insert-link',
        ...EDIT,
        from: at(0, 7),
        to: at(0, 11),
        href: 'https://example.com/',
      })
    ).toBe('accepted');
    expect(send(ANA, { kind: 'insert', ...start(), text: 'X' })).toBe('accepted');
    expect(send(ANA, { kind: 'insert-tab', ...start() })).toBe('accepted');
    expect(send(ANA, { kind: 'insert-break', ...start(), break: 'line' })).toBe('accepted');
    const xml = serializeOoxmlPart(composeOrderedPart(doc, BODY).part);
    const link = /<w:hyperlink\b.*?<\/w:hyperlink>/s.exec(xml)?.[0] ?? '';
    expect({
      ana: xml.includes('w:author="Ana"'),
      inLink: link.includes('w:author="Ana"'),
    }).toEqual({ ana: true, inLink: false });

    // Between Ben's words it is inside his insertion
    expect(send(ANA, { kind: 'insert', ...EDIT, place: at(0, first() + 1), text: 'Y' })).toBe(
      'policy-nested/nested'
    );
    expect(send(ANA, { kind: 'split', ...start() })).toBe('accepted');
    expect(textOf(1)?.startsWith('abcd')).toBe(true);
  });

  // Today: the keyboard's `inside` types at a control's edge in it, inside Ben's insertion; else
  // the words sit beside his control. In a control, a link's start is in the control
  test('at the edges of another person’s new control and link, the words are judged where they land', () => {
    const { doc, send, at } = setup();

    // "fee" struck, a copy of it in Ben's new control at 7, and "ee" of the copy in his new link
    const wrap = {
      kind: 'wrap-control',
      from: at(0, 4),
      to: at(0, 7),
      control: { type: 'richText' },
    };
    expect(send(BEN, { ...EDIT, ...wrap })).toBe('accepted');
    const link = {
      kind: 'insert-link',
      from: at(0, 8),
      to: at(0, 10),
      href: 'https://example.com/',
    };
    expect(send(BEN, { ...EDIT, ...link })).toBe('accepted');
    const control = addressOf(opens(doc, 'sdt')[0]!);
    const typed = (n: number, inside?: OrderedPlace) =>
      send(ANA, { kind: 'insert', ...EDIT, place: at(0, n), text: 'a', ...(inside && { inside }) });

    expect({ link: typed(8), start: typed(7, control), end: typed(10, control) }).toEqual({
      link: 'policy-nested/nested',
      start: 'policy-nested/nested',
      end: 'policy-nested/nested',
    });
    expect({ end: typed(10), start: typed(7) }).toEqual({ end: 'accepted', start: 'accepted' });
  });

  test('typing at the start of another person’s new link in the file’s control is in the control', () => {
    const file = docx(
      p(
        t('Party: ') +
          '<w:sdt><w:sdtPr><w:id w:val="5"/></w:sdtPr><w:sdtContent>' +
          `${t('Acme')}</w:sdtContent></w:sdt>`
      )
    );
    const { doc, send, at } = setup(loadOrderedPackage(packageOf(file)));

    // Ben's "abc" in the control, after "Ac", and his link over them
    expect(send(BEN, { kind: 'insert', ...EDIT, place: at(0, 9), text: 'abc' })).toBe('accepted');
    const link = {
      kind: 'insert-link',
      from: at(0, 9),
      to: at(0, 12),
      href: 'https://example.com/',
    };
    expect(send(BEN, { ...EDIT, ...link })).toBe('accepted');
    const control = addressOf(opens(doc, 'sdt')[0]!);
    const typed = (inside?: OrderedPlace) =>
      send(ANA, { kind: 'insert', ...EDIT, place: at(0, 9), text: 'a', ...(inside && { inside }) });
    expect({ plain: typed(), inside: typed(control) }).toEqual({
      plain: 'accepted',
      inside: 'accepted',
    });
  });

  // Today: Enter in a link writes two `w:hyperlink` elements and marks only the new paragraph
  // mark, so the part it split off holds the file's words in no one's insertion (r20
  // quick-short-2:120 typed at its start)
  test('typing in the part of the file’s link that another person’s Enter split off', () => {
    for (const splitter of [OLGA, BEN]) {
      const file = docx(p(`<w:hyperlink w:anchor="_Toc1">${t('Form Elements')}</w:hyperlink>`));
      const { send, at, textOf } = setup(loadOrderedPackage(packageOf(file)));

      // The Enter after "Form", then Ana's words at the second part's end, middle and start
      expect(send(splitter, { kind: 'split', ...EDIT, place: at(0, 4) })).toBe('accepted');
      const typed = (n: number) =>
        send(ANA, { kind: 'insert', ...EDIT, place: at(1, n), text: 'a' });
      expect({ end: typed(9), middle: typed(4), start: typed(0) }).toEqual({
        end: 'accepted',
        middle: 'accepted',
        start: 'accepted',
      });
      expect(textOf(1)).toBe('a Eleamentsa');
    }
  });

  test('a deletion of another person’s words that someone struck already does nothing there', () => {
    const { send, at, doc } = setup();
    expect(send(ANA, { kind: 'insert', ...EDIT, place: at(0, 4), text: 'abcd' })).toBe('accepted');
    expect(send(OLGA, { kind: 'delete', ...EDIT, from: at(0, 4), to: at(0, 7) })).toBe('accepted');
    const struck = () =>
      orderedViewParagraph(doc, BODY, 0)
        ?.chars.map((c) => c.item.dels.join(','))
        .join('|');
    const before = struck();
    // "abc" is struck by the organiser already: Ben's deletion leaves it as it is (policy 1)
    expect(send(BEN, { kind: 'delete', ...EDIT, from: at(0, 5), to: at(0, 7) })).toBe('accepted');
    expect(struck()).toBe(before);
    // Reaching the "d" no one struck is inside Ana's insertion
    expect(send(BEN, { kind: 'delete', ...EDIT, from: at(0, 6), to: at(0, 8) })).toBe(
      'policy-nested/nested'
    );
  });

  test('a control value that strikes another person’s pending words is inside their suggestion', () => {
    const value = (doc: OrderedDocument, text: string) => {
      const [control] = opens(doc, 'sdt');
      if (!control) throw new Error('fixture');
      return {
        kind: 'control-value',
        ...EDIT,
        control: addressOf(control),
        value: { kind: 'text', text },
      };
    };
    // On the file's words a party's value is a suggestion
    const first = setup();
    expect(first.textOf(2)).toBe('Party: Acme');
    expect(first.send(BEN, value(first.doc, 'Beta Ltd'))).toBe('accepted');

    const { doc, send, at, textOf } = setup();
    // Ana types in the control: a value now would strike her pending words
    expect(send(ANA, { kind: 'insert', ...EDIT, place: at(2, 9), text: 'X' })).toBe('accepted');
    expect(textOf(2)).toBe('Party: AcXme');
    expect(send(BEN, value(doc, 'Gamma'))).toBe('policy-nested/nested');
    // Her own value takes her words back and strikes the file's
    expect(send(ANA, value(doc, 'Delta'))).toBe('accepted');
    // Ben's value would strike Ana's value; the organiser's may
    expect(send(BEN, value(doc, 'Gamma'))).toBe('policy-nested/nested');
    expect(send(OLGA, value(doc, 'Epsilon'))).toBe('accepted');
  });

  test('a new row beside a row with another person’s pending cell format copies no record of it', () => {
    const { doc, send } = setup();
    const rows = opens(doc, 'tr');
    const cells = opens(doc, 'tc');
    const [first, second] = rows;
    if (!first || !second || !cells[0] || !cells[1]) throw new Error('fixture');
    // Ben shades the first row's cells: a new row beside it copies the shown fill and no record
    // of his, as the engine's `insertTableRow` does (today's check allows it)
    const fill = { op: 'setTableCellFill', color: { kind: 'hex', value: 'FFCC00' } };
    expect(
      send(BEN, {
        kind: 'table-property',
        ...EDIT,
        on: [addressOf(cells[0]), addressOf(cells[1])],
        op: fill,
      })
    ).toBe('accepted');
    expect(send(ANA, { kind: 'insert-row', ...EDIT, row: addressOf(first), where: 'below' })).toBe(
      'accepted'
    );
    const xml = serializeOoxmlPart(composeOrderedPart(doc, BODY).part);
    const [, added] = xml.match(/<w:tr[ >].*?<\/w:tr>/gs) ?? [];
    expect(added).toContain('w:fill="FFCC00"');
    expect(added).not.toContain('w:author="Ben"');
    expect(send(ANA, { kind: 'insert-row', ...EDIT, row: addressOf(second), where: 'below' })).toBe(
      'accepted'
    );
  });

  // r5 s2-short:2750. Ana's new row copies the shown cell properties of the row it goes above,
  // Ben's struck one: its first cell continues the merge that starts above it, in the file's
  // row. An accept and a reject of Ben's deletion leave her row as it was, so it is not inside
  // his suggestion (today's check calls it nested: a fault of that check)
  test('a new row in a vertical merge, above another person’s struck row, is beside it', () => {
    const merged = (merge: string, text: string) =>
      `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/>${merge}</w:tcPr>${p(t(text))}</w:tc>`;
    const row = (merge: string, text: string) =>
      `<w:tr>${merged(merge, text)}${merged('', `${text} fee`)}</w:tr>`;
    const file = docx(
      '<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr>' +
        '<w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>' +
        row('<w:vMerge w:val="restart"/>', 'Licence') +
        row('<w:vMerge/>', 'Two') +
        row('<w:vMerge/>', 'Three') +
        '</w:tbl>' +
        p(t('After.'))
    );
    const anasRow = (doc: OrderedDocument) =>
      /<w:tr><w:trPr><w:ins [^>]*w:author="Ana"[^>]*\/><\/w:trPr>.*?<\/w:tr>/
        .exec(serializeOoxmlPart(composeOrderedPart(doc, BODY).part))?.[0]
        .replace(/ w:(id|date|paraId|textId)="[^"]*"/g, '');
    for (const status of ['accepted', 'rejected'] as const) {
      const { doc, send } = setup(loadOrderedPackage(packageOf(file)));
      const second = () => addressOf(opens(doc, 'tr')[1]!);
      expect(send(BEN, { kind: 'delete-row', ...EDIT, row: second() })).toBe('accepted');
      expect(send(ANA, { kind: 'insert-row', ...EDIT, row: second(), where: 'above' })).toBe(
        'accepted'
      );
      const before = anasRow(doc);
      expect(before).toContain('<w:vMerge/>');
      const card = orderedCardOf(doc, 'S:ben-1:1.1')?.suggestions ?? [];
      expect(card).toEqual(['S:ben-1:1.1']);
      const seen = card.map((id) => ({
        suggestion: id,
        version: doc.suggestions.get(id)?.version,
      }));
      expect(send(OLGA, { kind: 'decide', cards: [{ suggestions: seen }], status })).toBe(
        'accepted'
      );
      expect({ status, row: anasRow(doc) }).toEqual({ status, row: before });
    }
  });

  // s2-short:1441. A party's new row is decided alone above another person's struck row, in a
  // merge or at a merge's start: removing the new row rewrites no cell of the struck row, as the
  // merge keeps its start. The organiser's reject was refused (`incomplete-group`)
  for (const [shape, merges] of [
    ['inside a merge', ['<w:vMerge w:val="restart"/>', '<w:vMerge/>', '<w:vMerge/>']],
    ['above a merge', ['', '<w:vMerge w:val="restart"/>', '<w:vMerge/>']],
  ] as const) {
    test(`a new row ${shape}, above another person’s struck row, is decided alone`, () => {
      const row = (merge: string, text: string) =>
        `<w:tr><w:tc><w:tcPr>${merge}</w:tcPr>${p(t(text))}</w:tc></w:tr>`;
      const file = docx(
        '<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr>' +
          '<w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid>' +
          merges.map((merge, k) => row(merge, `Row ${k}`)).join('') +
          '</w:tbl>' +
          p(t('After.'))
      );
      const bensRow = (doc: OrderedDocument) =>
        /<w:tr><w:trPr><w:del [^>]*w:author="Ben"[^>]*\/><\/w:trPr>.*?<\/w:tr>/.exec(
          serializeOoxmlPart(composeOrderedPart(doc, BODY).part)
        )?.[0];
      for (const status of ['accepted', 'rejected'] as const) {
        const { doc, send } = setup(loadOrderedPackage(packageOf(file)));
        const at = (k: number) => addressOf(opens(doc, 'tr')[k]!);
        expect(send(BEN, { kind: 'delete-row', ...EDIT, row: at(1) })).toBe('accepted');
        expect(send(ANA, { kind: 'insert-row', ...EDIT, row: at(0), where: 'below' })).toBe(
          'accepted'
        );
        const before = bensRow(doc);
        expect(before).toContain(merges[1]);
        const card = orderedCardOf(doc, 'S:ana-1:1.1')?.suggestions ?? [];
        expect(card).toEqual(['S:ana-1:1.1']);
        const seen = card.map((id) => ({
          suggestion: id,
          version: doc.suggestions.get(id)?.version,
        }));
        expect({
          status,
          verdict: send(OLGA, { kind: 'decide', cards: [{ suggestions: seen }], status }),
        }).toEqual({ status, verdict: 'accepted' });
        expect(doc.suggestions.get('S:ana-1:1.1')?.status).toBe(status);
        expect(doc.suggestions.get('S:ben-1:1.1')?.status).toBe('pending');
        expect(bensRow(doc)).toBe(before);
      }
    });
  }

  test('a column change cuts through another person’s new row', () => {
    const tc = (doc: OrderedDocument, k = 0) => {
      const item = opens(doc, 'tc')[k];
      if (!item) throw new Error('fixture');
      return addressOf(item);
    };
    // With only the file's rows, a party's column is a suggestion
    const first = setup();
    expect(
      first.send(ANA, { kind: 'insert-column', ...EDIT, cell: tc(first.doc), where: 'left' })
    ).toBe('accepted');

    const { doc, send } = setup();
    const [row] = opens(doc, 'tr');
    if (!row) throw new Error('fixture');
    // Ben adds a row: a new column, or a column struck, would change a cell in his row
    expect(send(BEN, { kind: 'insert-row', ...EDIT, row: addressOf(row), where: 'below' })).toBe(
      'accepted'
    );
    expect(send(ANA, { kind: 'insert-column', ...EDIT, cell: tc(doc, 1), where: 'right' })).toBe(
      'policy-nested/nested'
    );
    expect(send(ANA, { kind: 'delete-column', ...EDIT, cell: tc(doc, 1) })).toBe(
      'policy-nested/nested'
    );
    // A row beside his row is beside it
    expect(send(ANA, { kind: 'insert-row', ...EDIT, row: addressOf(row), where: 'above' })).toBe(
      'accepted'
    );
    expect(send(OLGA, { kind: 'insert-column', ...EDIT, cell: tc(doc, 1), where: 'right' })).toBe(
      'accepted'
    );
  });

  // Each new row has its own `w:ins`: a party's new row right above or below another person's
  // new row sits beside it, and today's check takes it back alone (allowed)
  test('a new row right beside another person’s new row is beside it', () => {
    const { doc, send } = setup();
    const row = (k: number) => addressOf(opens(doc, 'tr')[k]!);
    expect(send(BEN, { kind: 'insert-row', ...EDIT, row: row(0), where: 'below' })).toBe(
      'accepted'
    );

    // The file's row, Ana's, Ben's and the file's row: then Ana's below Ben's
    expect(send(ANA, { kind: 'insert-row', ...EDIT, row: row(1), where: 'above' })).toBe(
      'accepted'
    );
    expect(send(ANA, { kind: 'insert-row', ...EDIT, row: row(2), where: 'below' })).toBe(
      'accepted'
    );
    expect(opens(doc, 'tr').map((tr) => tr.by)).toEqual([
      null,
      'S:ana-1:1.1',
      'S:ben-1:1.1',
      'S:ana-1:2.1',
      null,
    ]);
  });

  // A tracked column takes its width from the cell before it. The organiser decides each new
  // column alone, also where that cell is another person's pending new cell: a reject gives it the
  // width back, and its own decision keeps the width or gives it on (`planRevisionBatch`,
  // `client/editor-columns-side-by-side.test.ts`). Today's check allows it
  test('a column that takes its width from another person’s new cell is beside their column', () => {
    const { doc, send } = setup();
    const tc = (k: number) => {
      const item = opens(doc, 'tc')[k];
      if (!item) throw new Error('fixture');
      return addressOf(item);
    };
    const body = () => serializeOoxmlPart(composeOrderedPart(doc, BODY).part);
    expect(send(ANA, { kind: 'insert-column', ...EDIT, cell: tc(0), where: 'right' })).toBe(
      'accepted'
    );
    // Right of Ana's new cell, the new column takes half of it, on a card of its own, and Ben's
    // take-back gives her cell its width again
    const before = body();
    expect(send(BEN, { kind: 'insert-column', ...EDIT, cell: tc(1), where: 'right' })).toBe(
      'accepted'
    );
    expect(orderedCardOf(doc, 'S:ben-1:1.1')?.suggestions).toEqual(['S:ben-1:1.1']);
    expect(send(BEN, { kind: 'retract', suggestions: ['S:ben-1:1.1'] })).toBe('accepted');
    expect(body()).toBe(before);
    // Left of it, the width comes from A1, the file's cell
    expect(send(BEN, { kind: 'insert-column', ...EDIT, cell: tc(1), where: 'left' })).toBe(
      'accepted'
    );
    // The organiser is not held by the party rules, suggesting or editing directly
    const anas = () => opens(doc, 'tc').findIndex((item) => item.by === 'S:ana-1:1.1');
    expect(send(OLGA, { kind: 'insert-column', ...EDIT, cell: tc(anas()), where: 'right' })).toBe(
      'accepted'
    );
    expect(
      send(OLGA, {
        kind: 'insert-column',
        part: BODY,
        mode: 'edit',
        cell: tc(anas()),
        where: 'right',
      })
    ).toBe('accepted');
  });

  // In a table with merged cells, Word puts a new column beside the first row's cell that covers
  // the named cell's column, at one index in every row (`applyMergedColumnInsertion`), and the
  // cell before each new cell lends it half its width. So the lender is read where the new cells
  // went, not beside the named cell
  test('in a table with merged cells, a column beside another person’s new cells is allowed', () => {
    const cell = (text: string, span = 1) =>
      `<w:tc><w:tcPr><w:tcW w:w="${3000 * span}" w:type="dxa"/>` +
      `${span > 1 ? `<w:gridSpan w:val="${span}"/>` : ''}</w:tcPr>${p(t(text))}</w:tc>`;
    const table =
      '<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid>' +
      '<w:gridCol w:w="3000"/><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>' +
      `<w:tr>${cell('Title', 2)}${cell('C0')}</w:tr>` +
      `<w:tr>${cell('A1')}${cell('B1')}${cell('C1')}</w:tr></w:tbl>`;
    // Ana's column right of A1 goes right of the title, in both rows. The second row's cells
    // are then A1, hers, B1 and C1
    const withAnas = () => {
      const room = setup(loadOrderedPackage(packageOf(docx(p(t('Before.')) + table))));
      const a1 = addressOf(opens(room.doc, 'tc')[2]!);
      expect(room.send(ANA, { kind: 'insert-column', ...EDIT, cell: a1, where: 'right' })).toBe(
        'accepted'
      );
      return { ...room, tc: (k: number) => addressOf(opens(room.doc, 'tc')[k]!) };
    };
    // Right of her cell in the second row is right of the title: Ben's cells go left of hers,
    // and the title and A1 lend their width (today's check allows it)
    const left = withAnas();
    expect(
      left.send(BEN, { kind: 'insert-column', ...EDIT, cell: left.tc(4), where: 'right' })
    ).toBe('accepted');
    // Right of B1 is right of her cell in the first row: her cells lend their width, and each
    // column is decided alone (today's check allows it)
    const right = withAnas();
    expect(
      right.send(BEN, { kind: 'insert-column', ...EDIT, cell: right.tc(5), where: 'right' })
    ).toBe('accepted');
    expect(orderedCardOf(right.doc, 'S:ana-1:1.1')?.suggestions).toEqual(['S:ana-1:1.1']);
  });

  test('a column over another person’s pending row height changes their records', () => {
    const { doc, send } = setup();
    const tc = (k: number) => addressOf(opens(doc, 'tc')[k]!);
    const [first] = opens(doc, 'tr');
    if (!first) throw new Error('fixture');
    const height = { op: 'setTableRowHeight', heightTwips: 480 };
    expect(send(BEN, { kind: 'table-property', ...EDIT, on: [addressOf(first)], op: height })).toBe(
      'accepted'
    );
    // Today's check: rejecting Ana's column alone would leave Ben's records with the lent
    // width, and the record on her new cell ties his row height to her column
    expect(send(ANA, { kind: 'insert-column', ...EDIT, cell: tc(0), where: 'right' })).toBe(
      'policy-nested/nested'
    );
    expect(send(ANA, { kind: 'insert-column', ...EDIT, cell: tc(2), where: 'right' })).toBe(
      'policy-nested/nested'
    );
    // The organiser's suggested column too: its reject would take his record on her new cell with
    // it, on no card of his (`table-group-off-card`). Her direct column makes no card
    expect(send(OLGA, { kind: 'insert-column', ...EDIT, cell: tc(0), where: 'right' })).toBe(
      'policy-nested/nested'
    );
    expect(
      send(OLGA, { kind: 'insert-column', ...EDIT, mode: 'edit', cell: tc(0), where: 'right' })
    ).toBe('accepted');
    // His row height on the other row: a column puts a cell in every row
    const { doc: other, send: again } = setup();
    expect(
      again(BEN, {
        kind: 'table-property',
        ...EDIT,
        on: [addressOf(opens(other, 'tr')[1]!)],
        op: height,
      })
    ).toBe('accepted');
    expect(
      again(ANA, {
        kind: 'insert-column',
        ...EDIT,
        cell: addressOf(opens(other, 'tc')[0]!),
        where: 'right',
      })
    ).toBe('policy-nested/nested');
  });

  // Word's rule (Word for Mac, 2026-10-30, `~$c2-as.docx`): a second author's table style takes
  // the table's one `w:tblPrChange` over, and the first author's name is gone from the file.
  // The room takes the table's record over too, but keeps the other person's pending row height
  // on its row's own `w:tblPrExChange` (Word's row form), so no person's change loses its
  // record (D17). Today's check finds the height's own record gone (`others_suggestions`), so a
  // party's style there is refused; the organiser's takes the table's record over.
  test('a table style over another person’s pending row height keeps their height recorded', () => {
    const { doc, send } = setup();
    const [first] = opens(doc, 'tr');
    if (!first) throw new Error('fixture');
    const height = { op: 'setTableRowHeight', heightTwips: 480 };
    expect(send(BEN, { kind: 'table-property', ...EDIT, on: [addressOf(first)], op: height })).toBe(
      'accepted'
    );
    const style = { op: 'setTableProperties', preferredWidth: { type: 'pct', value: 5000 } };
    const on = [addressOf(opens(doc, 'tbl')[0]!)];
    expect(send(ANA, { kind: 'table-property', ...EDIT, on, op: style })).toBe(
      'policy-not-own/others_suggestions'
    );
    expect(send(OLGA, { kind: 'table-property', ...EDIT, on, op: style })).toBe('accepted');
    const xml = serializeOoxmlPart(composeOrderedPart(doc, BODY).part);
    const authors = (name: string) =>
      [...xml.matchAll(new RegExp(`<w:${name} [^>]*w:author="(\\w+)"`, 'g'))].map((m) => m[1]);
    expect(authors('tblPrChange')).toEqual(['Olga']);
    expect(authors('tblPrExChange')).toEqual(['Ben']);
  });

  test('a new column through a row another person struck is inside their deletion', () => {
    const column = (where: 'left' | 'right', k: number) => {
      const { doc, send } = setup();
      const second = opens(doc, 'tr')[1];
      if (!second) throw new Error('fixture');
      expect(send(BEN, { kind: 'delete-row', ...EDIT, row: addressOf(second) })).toBe('accepted');
      const cell = addressOf(opens(doc, 'tc')[k]!);
      return [
        send(ANA, { kind: 'insert-column', ...EDIT, cell, where }),
        send(OLGA, { kind: 'insert-column', ...EDIT, cell, where }),
        send(OLGA, { kind: 'insert-column', ...EDIT, mode: 'edit', cell, where }),
      ];
    };
    // Its cell in Ben's struck row sits inside his deletion: today's check cannot take the
    // column back alone. At the left edge the check passes it by accident (the cell comes
    // before the deletion's range); the room refuses it in every place, the organiser's
    // suggested column too (`table-group-off-card`), but not her direct column, which makes no card
    for (const [where, k] of [
      ['left', 0],
      ['right', 0],
      ['left', 1],
      ['right', 1],
    ] as const)
      expect(column(where, k)).toEqual([
        'policy-nested/nested',
        'policy-nested/nested',
        'accepted',
      ]);
    // Her own struck row is hers to change
    const { doc, send } = setup();
    expect(send(ANA, { kind: 'delete-row', ...EDIT, row: addressOf(opens(doc, 'tr')[1]!) })).toBe(
      'accepted'
    );
    expect(
      send(ANA, {
        kind: 'insert-column',
        ...EDIT,
        cell: addressOf(opens(doc, 'tc')[0]!),
        where: 'right',
      })
    ).toBe('accepted');
  });

  // Today's check takes Ben's row back with Ana's format and allows it. The engine decides the
  // format with his row, and no card holds both: neither could be decided
  test('a format on the words of a row another person struck is nested in their deletion', () => {
    const { doc, send, textOf } = setup();
    const [row] = opens(doc, 'tr');
    if (!row) throw new Error('fixture');
    expect(send(BEN, { kind: 'delete-row', ...EDIT, row: addressOf(row) })).toBe('accepted');
    // "A1" in the struck row: Word marks the row, not a deletion around the words
    expect(textOf(4)).toBe('A1');
    const view = orderedViewParagraph(doc, BODY, 4);
    if (!view) throw new Error('fixture');
    const words = { from: orderedPlaceAt(view, 0), to: orderedPlaceAt(view, 2) };
    expect(send(ANA, { kind: 'format', ...EDIT, ...words, properties: [{ localName: 'b' }] })).toBe(
      'policy-nested/nested'
    );
  });

  test('a new link target strikes the link’s words: over another person’s words it is inside', () => {
    const { doc, send, at, textOf } = setup();
    const target = () => {
      const [link] = opens(doc, 'hyperlink');
      if (!link) throw new Error('fixture');
      return { kind: 'link-target', ...EDIT, link: addressOf(link), href: 'https://e.com/n' };
    };
    expect(textOf(1)).toBe('See the terms.');
    // Ben types in the link's words; Ana's new target would strike them
    expect(send(BEN, { kind: 'insert', ...EDIT, place: at(1, 7), text: 'x' })).toBe('accepted');
    expect(send(ANA, target())).toBe('policy-nested/nested');
    expect(send(OLGA, target())).toBe('accepted');
  });

  test('Enter in a paragraph with another person’s pending paragraph format is inside it', () => {
    const { send, at, markOf } = setup();
    const jc = { localName: 'jc', attributes: { val: 'center' } };
    // "Due in 30 days.": no one's pending format
    const due = at(8, 3);
    expect(
      send(ANA, { kind: 'paragraph-property', ...EDIT, marks: [markOf(0)], properties: [jc] })
    ).toBe('accepted');
    // The new paragraph would carry Ana's pending format under her name
    expect(send(BEN, { kind: 'split', ...EDIT, place: at(0, 4) })).toBe('policy-nested/nested');
    expect(send(ANA, { kind: 'split', ...EDIT, place: at(0, 4) })).toBe('accepted');
    expect(send(BEN, { kind: 'split', ...EDIT, place: due })).toBe('accepted');
  });

  test('a paragraph property on a mark another person struck is beside the deletion', () => {
    const { send, at, markOf } = setup();
    // The organiser proposes joining paragraphs 0 and 1: she strikes paragraph 0's mark
    expect(send(OLGA, { kind: 'delete', ...EDIT, from: at(0, 19), to: at(1, 0) })).toBe('accepted');
    const style = { localName: 'jc', attributes: { val: 'center' } };
    expect(
      send(BEN, { kind: 'paragraph-property', ...EDIT, marks: [markOf(0)], properties: [style] })
    ).toBe('accepted');
    // A format on struck text goes in the deletion (Word nests its record there), and today's
    // check cannot take it back alone (`room-policy-formats.test.ts`)
    expect(send(OLGA, { kind: 'delete', ...EDIT, from: at(0, 0), to: at(0, 3) })).toBe('accepted');
    expect(
      send(BEN, {
        kind: 'format',
        ...EDIT,
        from: at(0, 1),
        to: at(0, 2),
        properties: [{ localName: 'b' }],
      })
    ).toBe('policy-nested/nested');
  });

  // Word writes Ben's `w:pPrChange` beside Ana's `w:ins` on the mark, and today's check takes
  // it back alone (allowed). It joins Ana's card: one decision for her paragraph
  test('a paragraph property on another person’s new paragraph is beside their insertion', () => {
    const { doc, send, at, markOf } = setup();
    // Ana breaks paragraph 0 after "The fee": the first part ends with her new mark
    expect(send(ANA, { kind: 'split', ...EDIT, place: at(0, 7) })).toBe('accepted');
    const style = { localName: 'pStyle', attributes: { val: 'Heading1' } };
    expect(
      send(BEN, { kind: 'paragraph-property', ...EDIT, marks: [markOf(0)], properties: [style] })
    ).toBe('accepted');
    expect(orderedCardOf(doc, 'S:ana-1:1.1')?.suggestions).toEqual(['S:ana-1:1.1', 'S:ben-1:1.1']);
  });

  // Word keeps one `w:pPrChange`, so the second takes the first over (policy 2). Today's check
  // finds the first person's suggestion gone (`others_suggestions`): a party may not do it
  test('a paragraph format over another person’s pending one replaces it and reports it', () => {
    const { doc, send, markOf, replaced } = setup();
    const jc = (val: string) => ({ localName: 'jc', attributes: { val } });
    expect(
      send(ANA, {
        kind: 'paragraph-property',
        ...EDIT,
        marks: [markOf(0)],
        properties: [jc('center')],
      })
    ).toBe('accepted');
    expect(replaced).toEqual([]);
    const right = {
      kind: 'paragraph-property',
      ...EDIT,
      marks: [markOf(0)],
      properties: [jc('right')],
    };
    // Refused once applied, the take-over taken back with it: Ana's card is as it was
    expect(send(BEN, right)).toBe('policy-not-own/others_suggestions');
    expect(orderedCardOf(doc, 'S:ana-1:1.1')?.suggestions).toEqual(['S:ana-1:1.1']);
    expect(send(OLGA, right)).toBe('accepted');
    expect(replaced.at(-1)).toEqual({ suggestion: 'S:ana-1:1.1', by: 'S:olga-1:1.1' });
  });
});

describe('a take-back of one’s own words under another person’s deletion (s2-short:1000)', () => {
  /** The words a suggestion struck, in paragraph 0. */
  const struckBy = (doc: OrderedDocument, id: string) =>
    (orderedViewParagraph(doc, BODY, 0)?.chars ?? [])
      .filter((c) => c.item.dels.includes(id))
      .map((c) => c.ch)
      .join('');

  test('a party may not shrink the organiser’s deletion over their right-to-left words', () => {
    const { doc, send, at, textOf } = setup();
    // Ben types "עד " (step 1488), and the organiser strikes it with "fee " (step 1489)
    expect(send(BEN, { kind: 'insert', ...EDIT, place: at(0, 4), text: 'עד ' })).toBe('accepted');
    expect(send(OLGA, { kind: 'delete', ...EDIT, from: at(0, 4), to: at(0, 11) })).toBe('accepted');
    expect(struckBy(doc, 'S:olga-1:1.1')).toBe('עד fee ');
    // Ben's deletion over it takes his words back, and her deletion would lose them (step 1492)
    expect(send(BEN, { kind: 'delete', ...EDIT, from: at(0, 3), to: at(0, 13) })).toBe(
      'policy-not-own/others_suggestions'
    );
    expect(struckBy(doc, 'S:olga-1:1.1')).toBe('עד fee ');
    expect(textOf(0)).toBe('The עד fee is 100 USD.');
  });

  test('a party may not take back their left-to-right words from under it either', () => {
    const { doc, send, at } = setup();
    expect(send(BEN, { kind: 'insert', ...EDIT, place: at(0, 4), text: 'new ' })).toBe('accepted');
    expect(send(OLGA, { kind: 'delete', ...EDIT, from: at(0, 6), to: at(0, 12) })).toBe('accepted');
    expect(struckBy(doc, 'S:olga-1:1.1')).toBe('w fee ');
    // Only the struck "w" of Ben's words is under her deletion
    expect(send(BEN, { kind: 'delete', ...EDIT, from: at(0, 6), to: at(0, 7) })).toBe(
      'policy-not-own/others_suggestions'
    );
    // The words of his no one struck are his to take back
    expect(send(BEN, { kind: 'delete', ...EDIT, from: at(0, 4), to: at(0, 6) })).toBe('accepted');
    expect(struckBy(doc, 'S:olga-1:1.1')).toBe('w fee ');
  });

  test('a party takes back their own words that no one struck', () => {
    const { send, at, textOf } = setup();
    expect(send(BEN, { kind: 'insert', ...EDIT, place: at(0, 4), text: 'עד ' })).toBe('accepted');
    expect(send(BEN, { kind: 'delete', ...EDIT, from: at(0, 4), to: at(0, 7) })).toBe('accepted');
    expect(textOf(0)).toBe('The fee is 100 USD.');
  });

  test('the organiser may take back her own words under another person’s deletion', () => {
    const { doc, send, at, textOf } = setup();
    expect(send(OLGA, { kind: 'insert', ...EDIT, place: at(0, 4), text: 'עד ' })).toBe('accepted');
    expect(send(OTTO, { kind: 'delete', ...EDIT, from: at(0, 4), to: at(0, 11) })).toBe('accepted');
    expect(send(OLGA, { kind: 'delete', ...EDIT, from: at(0, 3), to: at(0, 13) })).toBe('accepted');
    // Her words go; the struck text stays in view
    expect(struckBy(doc, 'S:otto-1:1.1')).toBe('fee ');
    expect(textOf(0)).toBe('The fee is 100 USD.');
  });

  // Her format on his new words goes with them (`room-policy-take-back.test.ts`)
  test('nor take back their mark with another person’s property change on it', () => {
    const { send, at, markOf } = setup();
    const jc = { localName: 'jc', attributes: { val: 'center' } };
    // Ben breaks paragraph 0 after "The fee"
    expect(send(BEN, { kind: 'split', ...EDIT, place: at(0, 7) })).toBe('accepted');
    // Her paragraph property on his new mark would go with the join
    expect(
      send(OLGA, { kind: 'paragraph-property', ...EDIT, marks: [markOf(0)], properties: [jc] })
    ).toBe('accepted');
    const notOwn = 'policy-not-own/others_suggestions';
    expect(send(BEN, { kind: 'delete', ...EDIT, from: at(0, 7), to: at(1, 0) })).toBe(notOwn);
    expect(send(BEN, { kind: 'retract', suggestions: ['S:ben-1:1.1'] })).toBe(notOwn);
  });

  // Word nests the organiser's `w:rPrChange` in Ben's deleted run, and today's take-back of the
  // deletion keeps it, as the editor's reject does: her format stays pending
  test('may take back their deletion with another person’s format nested in it', () => {
    const { doc, send, at } = setup();
    expect(send(BEN, { kind: 'delete', ...EDIT, from: at(0, 4), to: at(0, 7) })).toBe('accepted');
    const bold = [{ localName: 'b' }];
    expect(
      send(OLGA, { kind: 'format', ...EDIT, from: at(0, 4), to: at(0, 7), properties: bold })
    ).toBe('accepted');
    expect(send(BEN, { kind: 'retract', suggestions: ['S:ben-1:1.1'] })).toBe('accepted');
    expect(struckBy(doc, 'S:ben-1:1.1')).toBe('');
    const formatted = (orderedViewParagraph(doc, BODY, 0)?.chars ?? [])
      .filter((c) => c.item.fmts.some((record) => record.suggestion === 'S:olga-1:1.1'))
      .map((c) => c.ch)
      .join('');
    expect(formatted).toBe('fee');
  });

  test('nor join over a new mark of theirs that another person struck', () => {
    const { send, at } = setup();
    expect(send(BEN, { kind: 'split', ...EDIT, place: at(0, 7) })).toBe('accepted');
    // The organiser proposes the join back: she strikes his new mark
    expect(send(OLGA, { kind: 'delete', ...EDIT, from: at(0, 7), to: at(1, 0) })).toBe('accepted');
    const notOwn = 'policy-not-own/others_suggestions';
    expect(send(BEN, { kind: 'delete', ...EDIT, from: at(0, 7), to: at(1, 0) })).toBe(notOwn);
    expect(send(BEN, { kind: 'retract', suggestions: ['S:ben-1:1.1'] })).toBe(notOwn);
  });

  test('the organiser may take back her own words under another person’s format', () => {
    const { send, at, textOf } = setup();
    expect(send(OLGA, { kind: 'insert', ...EDIT, place: at(0, 4), text: 'new ' })).toBe('accepted');
    expect(
      send(OTTO, {
        kind: 'format',
        ...EDIT,
        from: at(0, 4),
        to: at(0, 7),
        properties: [{ localName: 'i' }],
      })
    ).toBe('accepted');
    expect(send(OLGA, { kind: 'retract', suggestions: ['S:olga-1:1.1'] })).toBe('accepted');
    expect(textOf(0)).toBe('The fee is 100 USD.');
  });
});
