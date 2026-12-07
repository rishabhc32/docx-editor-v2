// Decisions commute on a filled prompt (task 9.6). Cy's format on a control's prompt, then Cy's
// typing over the prompt: the content drops the prompt's runs with the format record, so the
// format shows on no card while the typing is pending, and a decision on the typing leaves it
// pending with no card, as a take-back leaves its suggestion. Next to it, Bob's format on words in
// Dan's pending deletion. Each set of cards is decided in every order, as the room's acceptance
// check decides them, and every order gives the same answers and the same Word form.

import { describe, expect, test } from 'bun:test';
import { canonicalOoxmlFingerprint } from '../../../store/package/ooxml-serialize.ts';
import { applyOrderedChange } from '../change/apply.ts';
import { orderedCardSeen } from '../change/apply-decide.ts';
import { orderedIdMinter } from '../change/ids.ts';
import { openOrderedWordFile } from '../client/open.ts';
import { composeOrderedPart } from '../compose/compose.ts';
import { orderedCards } from '../decide.ts';
import { OrderedRefusal } from '../model/refusal.ts';
import type { OrderedDocument } from '../model/types.ts';
import { takeBack, withUndoRecord } from '../model/undo-record.ts';
import { apply, at, BODY, EDIT } from './change-apply-fixture.ts';
import { testPerson } from './test-persons.ts';
import { docx, p, t } from './word-fixtures.ts';

const FACE = '<w:rStyle w:val="PlaceholderText"/>';
/** Bob's pending bold on " here to ", in Dan's pending deletion. */
const BOBS =
  '<w:b/><w:rPrChange w:id="7" w:author="Bob" w:date="2026-10-28T08:00:00Z">' +
  '<w:rPr/></w:rPrChange>';
const FILE = docx(
  p(
    t('Name: ') +
      '<w:sdt><w:sdtPr><w:showingPlcHdr/><w:text/></w:sdtPr><w:sdtContent>' +
      `${t('Click or tap here to enter text.', FACE)}</w:sdtContent></w:sdt>${t(' end.')}`
  ) +
    p(
      t('Terms:') +
        '<w:del w:id="21" w:author="Dan" w:date="2026-10-28T09:00:00Z">' +
        `<w:r><w:rPr>${BOBS}</w:rPr><w:delText xml:space="preserve"> here to </w:delText></w:r>` +
        `</w:del>${t('end.')}`
    )
);

/** The room after Cy's format on the prompt's words and Cy's typing over the prompt. */
function room(): OrderedDocument {
  const { document: doc } = openOrderedWordFile(FILE, { file: 1 });
  const format = { kind: 'format', ...EDIT, from: at(doc, 0, 19), to: at(doc, 0, 23) } as const;
  apply(doc, 'cy:1', { ...format, properties: [{ localName: 'i' }] }, 'Cy');
  apply(doc, 'cy:2', { kind: 'insert', ...EDIT, place: at(doc, 0, 9), text: 'Q' }, 'Cy');
  return doc;
}

type Status = 'accepted' | 'rejected';

/**
 * The organiser's decision on the card that holds `first`, as their copy shows it just before:
 * `gone` when no card holds it, a stale card seen again and sent again.
 */
function decide(doc: OrderedDocument, first: string, status: Status, n: number): string {
  for (let attempt = 0; attempt < 2; attempt += 1) {
    const seen = orderedCardSeen(doc, first);
    if (!seen) {
      return 'gone';
    }

    const id = `olga:${n * 2 + attempt + 1}`;
    const change = { v: 1, id, kind: 'decide', cards: [{ suggestions: seen }], status } as const;
    try {
      applyOrderedChange(doc, change, {
        person: testPerson('Olga'),
        date: '2026-10-28T10:00:00Z',
        ids: orderedIdMinter(id),
      });
      return 'ok';
    } catch (error) {
      if (!(error instanceof OrderedRefusal) || error.reason !== 'stale-decision') {
        return `refused: ${error instanceof OrderedRefusal ? error.reason : String(error)}`;
      }
    }
  }

  return 'refused: stale twice';
}

function orders<T>(list: readonly T[]): T[][] {
  if (list.length <= 1) {
    return [[...list]];
  }

  return list.flatMap((head, i) =>
    orders([...list.slice(0, i), ...list.slice(i + 1)]).map((rest) => [head, ...rest])
  );
}

/** Each status for each card: every one of the 2^n choices. */
const statusesFor = (n: number): Status[][] =>
  n === 0
    ? [[]]
    : statusesFor(n - 1).flatMap((rest) => [
        ['accepted', ...rest] as Status[],
        ['rejected', ...rest] as Status[],
      ]);

/** The cards decided together, by their authors. */
const SETS = [
  ['Cy', 'Dan'],
  ['Cy', 'Bob'],
  ['Dan', 'Bob'],
  ['Cy', 'Dan', 'Bob'],
] as const;

describe("a filled prompt that held its typist's format, and other cards", () => {
  test('the room shows one card each for the typing, the deletion and the format', () => {
    expect(
      orderedCards(room())
        .map((card) => card.author)
        .sort()
    ).toEqual(['Bob', 'Cy', 'Dan']);
  });

  for (const authors of SETS)
    for (const statuses of statusesFor(authors.length))
      test(`${authors.map((a, i) => `${a} ${statuses[i]}`).join(', ')}: every order agrees`, () => {
        const doc = room();
        const firsts = authors.map(
          (author) => orderedCards(doc).find((card) => card.author === author)!.suggestions[0]!
        );
        const chosen = firsts.map((first, i) => ({ first, status: statuses[i]! }));
        const results = new Map<string, string>();
        for (const order of orders(chosen)) {
          const label = order.map((d) => authors[firsts.indexOf(d.first)]).join(' ');
          let print = '';
          const { record } = withUndoRecord(doc, () => {
            const answers = order.map((d, n) => decide(doc, d.first, d.status, n));
            const form = canonicalOoxmlFingerprint(composeOrderedPart(doc, BODY).part);
            print = `${answers.join(',')}|${form}`;
          });
          takeBack(doc, record);
          results.set(label, print);
        }

        const first = [...results.values()][0]!;
        expect([...results].filter(([, print]) => print !== first).map(([label]) => label)).toEqual(
          []
        );
        expect(first.split('|')[0]).not.toContain('refused');
      });
});
