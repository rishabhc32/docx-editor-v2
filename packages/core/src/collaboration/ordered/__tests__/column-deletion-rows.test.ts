// A direct column deletion that takes every cell of a row: the engine's untracked op removes that
// row too, as Word does in a table with merged cells (D17). The room struck the cells and kept
// the row, so the saved file held a `w:tr` with no `w:tc`, and a pending header row record on it
// had no paragraph to show at (hunt room s2-8, the organiser's `delete-column`).

import { describe, expect, test } from 'bun:test';
import { serializeOoxmlPart } from '../../../store/package/ooxml-tree.ts';
import { orderedCardSeen } from '../change/apply-decide.ts';
import { composeOrderedPart } from '../compose/compose.ts';
import { loadOrderedPackage } from '../load/load.ts';
import type { OrderedDocument } from '../model/types.ts';
import { addressOf, apply, BODY, DIRECT, EDIT, opens, refusal } from './change-apply-fixture.ts';
import { checkSaveAndLoad } from './sessions/session.ts';
import { docx, packageOf, p, t } from './word-fixtures.ts';

const cell = (text: string, props: string) => `<w:tc><w:tcPr>${props}</w:tcPr>${p(t(text))}</w:tc>`;
const width = '<w:tcW w:w="3000" w:type="dxa"/>';
// Two columns: a first row over both, and a second row of two cells
const SPANNED = docx(
  p(t('Before.')) +
    '<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr>' +
    '<w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>' +
    `<w:tr>${cell('Fee and rate', '<w:tcW w:w="6000" w:type="dxa"/><w:gridSpan w:val="2"/>')}</w:tr>` +
    `<w:tr>${cell('100', width)}${cell('5', width)}</w:tr>` +
    '</w:tbl>' +
    p(t('After.'))
);

const EMPTY_ROW = /<w:tr>(?:(?!<w:tc>).)*?<\/w:tr>/;
const tableOf = (doc: OrderedDocument): string =>
  serializeOoxmlPart(composeOrderedPart(doc, BODY).part).match(/<w:tbl>.*<\/w:tbl>/)?.[0] ?? '';

/** Bob's pending header row (a record on the first row), then Olive's direct column deletion. */
function deleted(): OrderedDocument {
  const doc = loadOrderedPackage(packageOf(SPANNED));
  const op = { op: 'setTableProperties', headerRowCount: 1 } as const;
  apply(
    doc,
    'bob:1',
    { kind: 'table-property', ...EDIT, on: [addressOf(opens(doc, 'tbl')[0]!)], op },
    'Bob'
  );
  apply(
    doc,
    'olive:1',
    { kind: 'delete-column', ...DIRECT, cell: addressOf(opens(doc, 'tc')[1]!) },
    'Olive'
  );
  return doc;
}

describe('a direct column deletion that takes every cell of a row', () => {
  test('takes the row too, with the pending records on it, as the engine does', () => {
    const doc = deleted();
    const table = tableOf(doc);
    expect(table.match(EMPTY_ROW)?.[0]).toBeUndefined();
    const rows = table.match(/<w:tr>/g)?.length;
    expect({ rows, header: table.includes('w:tblHeader') }).toEqual({ rows: 1, header: false });
    expect(table).toContain('>5<');
    checkSaveAndLoad(doc, 'a direct column deletion that took a row', packageOf(SPANNED));
  });

  test("Bob's card is decidable both ways after it", () => {
    for (const status of ['accepted', 'rejected'] as const) {
      const doc = deleted();
      const seen = orderedCardSeen(doc, 'S:bob:1.1');
      const decide = { kind: 'decide' as const, cards: [{ suggestions: seen ?? [] }], status };
      const outcome = refusal(doc, 'olive:2', decide, 'Olive');
      expect({ status, seen: seen?.map((s) => s.suggestion), outcome }).toEqual({
        status,
        seen: ['S:bob:1.1'],
        outcome: 'applied',
      });
      expect(tableOf(doc)).not.toMatch(EMPTY_ROW);
    }
  });
});
