// A file's pending move with one half in a control's prompt: its source (`w:moveFrom`) or its
// destination (`w:moveTo`). Content in the prompt's place would take that half to the glossary,
// which is a document of its own (ECMA-376 Part 1, 17.12), while a move's halves pair by their
// range's name in one document (17.13.5.21 to 17.13.5.24). So every person's fill there is
// refused: a party's as nested (`fillsOthersPrompt`), the organiser's as the engine refuses it
// (`fillsMovedPrompt`). Before, the room took the organiser's fill and dropped that half with the
// prompt: a reject gave the source back without its range, and a reopen named a new move.
// Deciding the move first lets the content in.

import { describe, expect, test } from 'bun:test';
import { orderedCardSeen } from '../change/apply-decide.ts';
import { applyOrderedChange } from '../change/apply.ts';
import { openOrderedWordFile } from '../client/open.ts';
import { orderedPackageBytes } from '../compose/package.ts';
import { orderedCards } from '../decide.ts';
import type { OrderedDocument } from '../model/types.ts';
import { OrderedRoom } from '../room/room.ts';
import { suggestionsOnlyPolicy } from '../room/suggestions-only.ts';
import { addressOf, at, DIRECT, EDIT, opens, partsOf } from './change-apply-fixture.ts';
import { checkEveryCard, checkFold, mediaStore } from './fold-check.ts';
import { actor } from './room-harness.ts';
import { docx, MATRIX_EXTRAS, p, t } from './word-fixtures.ts';

const FACE = '<w:rStyle w:val="PlaceholderText"/>';
const BY = 'w:author="Cara" w:date="2026-01-01T00:00:00Z"';

/** One half of Cara's move of "or ": its range, its words and the range's end. */
const half = (kind: 'moveFrom' | 'moveTo', words: string) =>
  `<w:${kind}RangeStart w:id="${kind === 'moveFrom' ? 40 : 42}" ${BY} w:name="move1"/>` +
  `<w:${kind} w:id="${kind === 'moveFrom' ? 41 : 43}" ${BY}>${words}</w:${kind}>` +
  `<w:${kind}RangeEnd w:id="${kind === 'moveFrom' ? 40 : 42}"/>`;
const prompt = (inside: string) =>
  t('Prompt: ') +
  '<w:sdt><w:sdtPr><w:showingPlcHdr/></w:sdtPr><w:sdtContent>' +
  t('Click ', FACE) +
  inside +
  t('tap her', FACE) +
  t('e to enter text.', FACE) +
  '</w:sdtContent></w:sdt>' +
  t(' After.');

const SHAPES = [
  {
    name: 'the source in the prompt',
    file: docx(
      p(prompt(half('moveFrom', t('or ', FACE)))) + p(half('moveTo', t('or ')) + t('Next.')),
      MATRIX_EXTRAS
    ),
    line: 0,
  },
  {
    name: 'the destination in the prompt',
    file: docx(
      p(half('moveFrom', t('or ')) + t('Next.')) + p(prompt(half('moveTo', t('or ', FACE)))),
      MATRIX_EXTRAS
    ),
    line: 1,
  },
];

const CY = actor('Cy', 'cy-1', 'party');
const OLGA = actor('Olga', 'olga-1', 'organiser');

/** A value and words typed over the prompt, as a suggestion or a direct edit. */
function fills(doc: OrderedDocument, line: number, mode: typeof EDIT | typeof DIRECT) {
  return {
    value: {
      kind: 'control-value',
      ...mode,
      control: addressOf(opens(doc, 'sdt')[0]!),
      value: { kind: 'text', text: 'Jo' },
    },
    typing: { kind: 'insert', ...mode, place: at(doc, line, 11), text: 'Jo' },
  };
}

function roomOn(bytes: Uint8Array) {
  let tick = 0;
  const { document, base } = openOrderedWordFile(bytes, { file: 1 });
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

describe("content over a prompt that holds one half of the file's pending move", () => {
  for (const shape of SHAPES) {
    test(`${shape.name}: every fill is refused, after a reopen too, and the document stays`, () => {
      const saved = orderedPackageBytes(roomOn(shape.file).doc, roomOn(shape.file).base);
      for (const bytes of [shape.file, saved]) {
        for (const [who, mode, refusal] of [
          [CY, EDIT, 'policy-nested/nested'],
          [OLGA, EDIT, 'apply-refused/engine-refused'],
          [OLGA, DIRECT, 'apply-refused/engine-refused'],
        ] as const) {
          for (const [kind, fill] of Object.entries(fills(roomOn(bytes).doc, shape.line, mode))) {
            const { doc, send } = roomOn(bytes);
            const before = partsOf(doc)[0];
            expect([who.person.name, mode.mode, kind, send(who, fill)]).toEqual([
              who.person.name,
              mode.mode,
              kind,
              refusal,
            ]);
            expect(partsOf(doc)[0]).toBe(before);
          }
        }
      }
    });

    test(`${shape.name}: once the organiser decides the move, a fill goes in`, async () => {
      for (const status of ['accepted', 'rejected'] as const) {
        const { doc, base, send } = roomOn(shape.file);
        const [move] = orderedCards(doc);
        const seen = move ? orderedCardSeen(doc, move.id) : undefined;
        expect(send(OLGA, { kind: 'decide', cards: [{ suggestions: seen }], status })).toBe(
          'accepted'
        );
        expect(send(CY, fills(doc, shape.line, EDIT).value)).toBe('accepted');
        const label = `${shape.name}, the move ${status}`;
        await checkFold(doc, base, mediaStore(base), label);
        expect(await checkEveryCard(doc, base, mediaStore(base), label)).toBe(1);
      }
    });
  }
});
