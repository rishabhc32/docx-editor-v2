// A bookmark or a file's pending deletion or insertion inside a control's prompt, and a party's
// or the organiser's content in the prompt's place. The content takes the prompt's place inside
// the bookmark, and the deletion or insertion goes with the prompt words it marks: the glossary
// keeps them with the prompt, so a reject shows them again, as the engine shows them, also when
// the room decides after a reopen (the prompt then comes from the glossary, and its mark is a
// card again). A party's content over the file's pending mark would drop a suggestion that is not
// theirs (`fillsOthersPrompt`).

import { describe, expect, test } from 'bun:test';
import { orderedCardSeen } from '../change/apply-decide.ts';
import { applyOrderedChange } from '../change/apply.ts';
import { openOrderedWordFile } from '../client/open.ts';
import { orderedPackageBytes } from '../compose/package.ts';
import { orderedCards } from '../decide.ts';
import type { OrderedDocument } from '../model/types.ts';
import { OrderedRoom } from '../room/room.ts';
import { suggestionsOnlyPolicy } from '../room/suggestions-only.ts';
import { addressOf, at, EDIT, opens, partsOf } from './change-apply-fixture.ts';
import { checkEveryCard, checkFold, mediaStore } from './fold-check.ts';
import { actor } from './room-harness.ts';
import { docx, MATRIX_EXTRAS, p, t } from './word-fixtures.ts';

const FACE = '<w:rStyle w:val="PlaceholderText"/>';
const START = '<w:bookmarkStart w:id="7" w:name="mark"/>';
const END = '<w:bookmarkEnd w:id="7"/>';
const ADDED =
  '<w:ins w:id="32" w:author="Cara" w:date="2026-01-01T00:00:00Z">' + t('or ', FACE) + '</w:ins>';
const STRUCK =
  '<w:del w:id="31" w:author="Cara" w:date="2026-01-01T00:00:00Z">' +
  `<w:r><w:rPr>${FACE}</w:rPr><w:delText xml:space="preserve">or </w:delText></w:r></w:del>`;
const file = (prompt: string, before = '') =>
  docx(
    p(
      before +
        t('Prompt: ') +
        `<w:sdt><w:sdtPr><w:showingPlcHdr/></w:sdtPr><w:sdtContent>${prompt}</w:sdtContent></w:sdt>` +
        t(' After.')
    ) + p(t('Next.')),
    MATRIX_EXTRAS
  );

const SHAPES = [
  {
    name: 'a whole bookmark',
    file: file(
      t('Click ', FACE) + START + t('or tap her', FACE) + END + t('e to enter text.', FACE)
    ),
    filled: ['Prompt: ', 'bookmarkStart', 'Jo', 'bookmarkEnd', ' After.'],
    prompt: [
      'Prompt: ',
      'bookmarkStart',
      'Click ',
      'or tap her',
      'e to enter text.',
      'bookmarkEnd',
      ' After.',
    ],
  },
  {
    name: "a bookmark's end",
    file: file(
      t('Click ', FACE) + t('or tap her', FACE) + END + t('e to enter text.', FACE),
      START
    ),
    filled: ['bookmarkStart', 'Prompt: ', 'Jo', 'bookmarkEnd', ' After.'],
    prompt: [
      'bookmarkStart',
      'Prompt: ',
      'Click ',
      'or tap her',
      'e to enter text.',
      'bookmarkEnd',
      ' After.',
    ],
  },
  {
    name: "the file's pending deletion",
    file: file(t('Click ', FACE) + STRUCK + t('tap her', FACE) + t('e to enter text.', FACE)),
    filled: ['Prompt: ', 'Jo', ' After.'],
    prompt: ['Prompt: ', 'Click ', '-or ', 'tap her', 'e to enter text.', ' After.'],
    files: true,
  },
  {
    name: "the file's pending insertion",
    file: file(t('Click ', FACE) + ADDED + t('tap her', FACE) + t('e to enter text.', FACE)),
    filled: ['Prompt: ', 'Jo', ' After.'],
    prompt: ['Prompt: ', 'Click ', '+or ', 'tap her', 'e to enter text.', ' After.'],
    files: true,
  },
];

const CY = actor('Cy', 'cy-1', 'party');
const OLGA = actor('Olga', 'olga-1', 'organiser');

const FILLS: Readonly<Record<string, (doc: OrderedDocument) => object>> = {
  value: (doc) => ({
    kind: 'control-value',
    ...EDIT,
    control: addressOf(opens(doc, 'sdt')[0]!),
    value: { kind: 'text', text: 'Jo' },
  }),
  typing: (doc) => ({ kind: 'insert', ...EDIT, place: at(doc, 0, 11), text: 'Jo' }),
};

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

/**
 * The first paragraph's words and bookmark markers in order; a struck word is `-word`, an
 * inserted one `+word`.
 */
function sketch(doc: OrderedDocument): string[] {
  const first = /<w:p[ >].*?<\/w:p>/s.exec(partsOf(doc)[0]!.replace(/^.*?<w:body>/s, ''))?.[0];
  const found = (first ?? '').matchAll(
    /<w:ins [^>]*>|<\/w:ins>|<w:t(?: [^>]*)?>([^<]*)<\/w:t>|<w:delText(?: [^>]*)?>([^<]*)<|<w:(bookmarkStart|bookmarkEnd) /g
  );
  let inserted = false;
  const out: string[] = [];
  for (const [whole, text, struck, marker] of found) {
    if (whole.startsWith('<w:ins')) {
      inserted = true;
    } else if (whole === '</w:ins>') {
      inserted = false;
    } else {
      out.push(marker ?? (struck !== undefined ? `-${struck}` : `${inserted ? '+' : ''}${text}`));
    }
  }

  return out;
}

/**
 * The organiser's decision on the one card, live or in the saved Word file reopened: the room,
 * its first paragraph and its cards after it.
 */
function decided(bytes: Uint8Array, by: typeof CY, fill: object, status: string, reopen: boolean) {
  const live = roomOn(bytes);
  expect(live.send(by, fill)).toBe('accepted');
  const room = reopen ? roomOn(orderedPackageBytes(live.doc, live.base)) : live;
  const [card, ...others] = orderedCards(room.doc);
  expect(others).toEqual([]);
  const seen = card ? orderedCardSeen(room.doc, card.id) : undefined;
  expect(seen).toBeDefined();
  expect(room.send(OLGA, { kind: 'decide', cards: [{ suggestions: seen }], status })).toBe(
    'accepted'
  );
  return { room, sketch: sketch(room.doc), cards: orderedCards(room.doc).length };
}

describe("a fill over a prompt that holds a bookmark or the file's pending deletion or insertion", () => {
  for (const shape of SHAPES) {
    for (const by of [CY, OLGA]) {
      test(`${shape.name}, ${by.person.name}: each fill decided both ways, after a reopen too`, async () => {
        for (const [kind, make] of Object.entries(FILLS)) {
          const fill = make(roomOn(shape.file).doc);
          if (by === CY && shape.files) {
            const { doc, send } = roomOn(shape.file);
            expect([kind, send(CY, fill)]).toEqual([kind, 'policy-nested/nested']);
            expect(sketch(doc)).toEqual(shape.prompt);
            continue;
          }

          // The file's mark is a card again once the prompt shows, and only then
          const marked = shape.files ? 1 : 0;
          for (const reopen of [false, true]) {
            const rejected = decided(shape.file, by, fill, 'rejected', reopen);
            expect({ kind, reopen, rejected: rejected.sketch, cards: rejected.cards }).toEqual({
              kind,
              reopen,
              rejected: shape.prompt,
              cards: marked,
            });
            const again = roomOn(orderedPackageBytes(rejected.room.doc, rejected.room.base));
            expect({ kind, reopen, saved: sketch(again.doc) }).toEqual({
              kind,
              reopen,
              saved: shape.prompt,
            });
            const label = `${shape.name}, ${kind}, rejected after a reopen`;
            if (reopen) {
              const { doc, base } = rejected.room;
              await checkFold(doc, base, mediaStore(base), label);
              expect(await checkEveryCard(doc, base, mediaStore(base), label)).toBe(marked);
            }

            const accepted = decided(shape.file, by, fill, 'accepted', reopen);
            expect({ kind, reopen, accepted: accepted.sketch, cards: accepted.cards }).toEqual({
              kind,
              reopen,
              accepted: shape.filled,
              cards: 0,
            });
          }

          const { doc, base, send } = roomOn(shape.file);
          expect(send(by, fill)).toBe('accepted');
          await checkFold(doc, base, mediaStore(base), `${shape.name}, ${kind}`);
          expect(await checkEveryCard(doc, base, mediaStore(base), `${shape.name}, ${kind}`)).toBe(
            1
          );
        }
      });
    }
  }
});
