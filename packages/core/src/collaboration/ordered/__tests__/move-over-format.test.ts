// A move of words under a pending format record (found by a random room session). The move's
// copy takes the words' face as it shows, with no record, so the format stayed on the copy after
// a reject of the format; and while the move was pending the engine's planner grouped the format
// with the move, so the format's own card could not be decided. The move is refused by name, as
// a move of words another suggestion inserted or struck is; once the format is decided, it moves.

import { describe, expect, test } from 'bun:test';
import { serializeOoxmlPart } from '../../../store/package/ooxml-tree.ts';
import { orderedCardSeen } from '../change/apply-decide.ts';
import { composeOrderedPart } from '../compose/compose.ts';
import { openOrderedWordFile } from '../client/open.ts';
import type { OrderedDocument } from '../model/types.ts';
import { apply, APPLY_FILE, at, BODY, DIRECT, EDIT, refusal } from './change-apply-fixture.ts';
import { docx, p, t } from './word-fixtures.ts';

const UNDERLINE = [{ localName: 'u', attributes: { val: 'single' } }];

/** The fixture with Ana's pending underline on "fee" (0, 4 to 7); its suggestion id. */
function underlined(): { doc: OrderedDocument; format: string } {
  const { document: doc } = openOrderedWordFile(APPLY_FILE, { file: 1 });
  const { suggestions } = apply(doc, 'ana:1', {
    kind: 'format',
    ...EDIT,
    from: at(doc, 0, 4),
    to: at(doc, 0, 7),
    properties: UNDERLINE,
  });
  const [format] = suggestions;
  if (!format) {
    throw new Error('no format suggestion');
  }

  return { doc, format };
}

const moveOf = (
  doc: OrderedDocument,
  from: number,
  to: number,
  mode: typeof EDIT | typeof DIRECT = EDIT
) =>
  ({
    kind: 'move',
    ...mode,
    from: at(doc, 0, from),
    to: at(doc, 0, to),
    place: at(doc, 8, 4),
  }) as const;

const underlines = (doc: OrderedDocument) =>
  (serializeOoxmlPart(composeOrderedPart(doc, BODY).part).match(/<w:u w:val="single"\/>/g) ?? [])
    .length;

describe('a move of words under a pending format record', () => {
  test('is refused by name for every person, over the whole record or a part of it', () => {
    const { doc } = underlined();
    for (const [from, to] of [
      [4, 7],
      [4, 6],
      [3, 8],
    ] as const) {
      expect(refusal(doc, 'bob:1', moveOf(doc, from, to), 'Bob')).toBe('move-of-suggestion');
      expect(refusal(doc, 'ana:2', moveOf(doc, from, to))).toBe('move-of-suggestion');
      expect(refusal(doc, 'olive:1', moveOf(doc, from, to, DIRECT), 'Olive')).toBe(
        'move-of-suggestion'
      );
    }
  });

  test("is refused under a file's own format record", () => {
    const record =
      '<w:r><w:rPr><w:b/><w:rPrChange w:id="7" w:author="Writer" w:date="2026-01-05T10:00:00Z">' +
      '<w:rPr/></w:rPrChange></w:rPr><w:t>fee</w:t></w:r>';
    const { document: doc } = openOrderedWordFile(
      docx(p(t('The ') + record + t(' is due.')) + p(t('Paid later.'))),
      { file: 1 }
    );
    const move = {
      kind: 'move',
      ...EDIT,
      from: at(doc, 0, 4),
      to: at(doc, 0, 7),
      place: at(doc, 1, 4),
    } as const;
    expect(refusal(doc, 'bob:1', move, 'Bob')).toBe('move-of-suggestion');
  });

  test('applies once the format is decided, and the copy shows the decided face', () => {
    for (const status of ['accepted', 'rejected'] as const) {
      const { doc, format } = underlined();
      const card = orderedCardSeen(doc, format);
      if (!card) {
        throw new Error('no card for the format');
      }

      apply(doc, 'olive:1', { kind: 'decide', cards: [{ suggestions: card }], status }, 'Olive');
      const before = underlines(doc);
      expect(refusal(doc, 'bob:1', moveOf(doc, 4, 7), 'Bob')).toBe('applied');
      expect(underlines(doc)).toBe(status === 'accepted' ? before + 1 : 0);
    }
  });
});
