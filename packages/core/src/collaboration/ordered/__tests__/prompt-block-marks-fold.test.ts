// A control filled with a pending value, whose prompt a glossary block that an earlier build wrote
// keeps with marks: the end and reference of a comment that ended in the prompt, which the body
// kept beside the value too or lost to the block alone. A reject shows the prompt again with only
// a comment's marker that the body lacks, of a comment the file holds (`lackedMarker`); any other
// mark names an item of the glossary's own document, or one the body holds already. The engine's
// decision on the saved file shows the same (`checkEveryCard`), live and after a save and reopen.

import { describe, expect, test } from 'bun:test';
import { strFromU8, unzipSync } from 'fflate';
import { orderedCardSeen } from '../change/apply-decide.ts';
import { openOrderedWordFile } from '../client/open.ts';
import { orderedPackageBytes } from '../compose/package.ts';
import { orderedCards } from '../decide.ts';
import { apply, partsOf } from './change-apply-fixture.ts';
import { checkEveryCard, checkFold, mediaStore } from './fold-check.ts';
import { docx, MATRIX_EXTRAS, p, R, t, W, WML_CT } from './word-fixtures.ts';

const FACE = '<w:rStyle w:val="PlaceholderText"/>';
const START = '<w:commentRangeStart w:id="0"/>';
const END = '<w:commentRangeEnd w:id="0"/>';
const REFERENCE = '<w:r><w:commentReference w:id="0"/></w:r>';
const BOOKMARK = '<w:bookmarkStart w:id="5" w:name="block"/><w:bookmarkEnd w:id="5"/>';
const OTHER =
  '<w:commentRangeStart w:id="9"/><w:commentRangeEnd w:id="9"/><w:r><w:commentReference w:id="9"/></w:r>';
const PROMPT = ['Click ', 'or tap her', 'e to enter text.'];
const AFTER = ['end 0', 'reference 0'];

/**
 * Cara's comment (`w:id` 0) starts before a plain text control that holds Ana's pending value and,
 * unless `lacks`, the comment's end after it. The block holds `inBlock` after "or tap her".
 */
function older(inBlock: string, lacks = false): Uint8Array {
  const glossary =
    `<w:glossaryDocument xmlns:w="${W}"><w:docParts><w:docPart><w:docPartPr><w:name w:val="Prompt1"/>` +
    '<w:category><w:name w:val="General"/><w:gallery w:val="placeholder"/></w:category></w:docPartPr>' +
    `<w:docPartBody>${p(t('Click ', FACE) + t('or tap her', FACE) + inBlock + t('e to enter text.', FACE))}` +
    '</w:docPartBody></w:docPart></w:docParts></w:glossaryDocument>';
  const control =
    '<w:sdt><w:sdtPr><w:placeholder><w:docPart w:val="Prompt1"/></w:placeholder><w:text/></w:sdtPr>' +
    '<w:sdtContent><w:ins w:id="1" w:author="Ana" w:date="2026-01-02T00:00:00Z">' +
    `${t('Party b')}</w:ins>${lacks ? '' : END + REFERENCE}</w:sdtContent></w:sdt>`;
  return docx(p(START + t('Prompt: ') + control) + p(t('Next.')), {
    ...MATRIX_EXTRAS,
    parts: { ...MATRIX_EXTRAS.parts, 'word/glossary/document.xml': glossary },
    relationships:
      (MATRIX_EXTRAS.relationships ?? '') +
      `<Relationship Id="rIdGlossary" Type="${R}/glossaryDocument" Target="glossary/document.xml"/>`,
    contentTypes:
      (MATRIX_EXTRAS.contentTypes ?? '') +
      `<Override PartName="/word/glossary/document.xml" ContentType="${WML_CT}.document.glossary+xml"/>`,
  });
}

const SHAPES = [
  {
    name: "the comment's end and reference, which the body holds: once, at the prompt's end",
    file: older(END + REFERENCE),
    shows: [...PROMPT, ...AFTER],
  },
  {
    name: "the comment's end and reference, which the body lacks: from the block",
    file: older(END + REFERENCE, true),
    shows: [PROMPT[0]!, PROMPT[1]!, ...AFTER, PROMPT[2]!],
  },
  {
    name: "a bookmark of the glossary's own: not in the body",
    file: older(BOOKMARK),
    shows: [...PROMPT, ...AFTER],
  },
  {
    name: 'a comment the file does not hold: not in the body',
    file: older(OTHER),
    shows: [...PROMPT, ...AFTER],
  },
];

/** The first paragraph's words and marks in order: `"Prompt: "`, `start 0`, `bookmark 5`, and so on. */
function sketch(xml: string): string[] {
  const NAMES: Record<string, string> = {
    commentRangeStart: 'start',
    commentRangeEnd: 'end',
    commentReference: 'reference',
    bookmarkStart: 'bookmark',
    bookmarkEnd: 'bookmark end',
  };
  const first = /<w:p[ >].*?<\/w:p>/s.exec(xml.replace(/^.*?<w:body>/s, ''))?.[0] ?? '';
  const found = first.matchAll(/<w:t(?: [^>]*)?>([^<]*)<\/w:t>|<w:(\w+) w:id="(\d+)"[^>]*\/>/g);
  return [...found].flatMap(([, text, name, id]) =>
    text !== undefined ? [text] : NAMES[name!] ? [`${NAMES[name!]} ${id}`] : []
  );
}

describe('a prompt shown again from a block an earlier build wrote', () => {
  for (const shape of SHAPES) {
    test(`${shape.name}, after a reject, a save and reopen, and a save`, async () => {
      const shows = ['start 0', 'Prompt: ', ...shape.shows];
      const { document: doc, base } = openOrderedWordFile(shape.file, { file: 1 });
      await checkFold(doc, base, mediaStore(base), shape.name);
      expect(await checkEveryCard(doc, base, mediaStore(base), shape.name)).toBe(1);

      const [card] = orderedCards(doc);
      const suggestions = card ? orderedCardSeen(doc, card.id) : null;
      expect(suggestions).not.toBeNull();
      apply(
        doc,
        'olive:1',
        { kind: 'decide', cards: [{ suggestions: suggestions! }], status: 'rejected' },
        'Olive'
      );
      expect(sketch(partsOf(doc)[0]!)).toEqual(shows);

      const reopened = openOrderedWordFile(orderedPackageBytes(doc, base), { file: 2 });
      expect(sketch(partsOf(reopened.document)[0]!)).toEqual(shows);
      const again = orderedPackageBytes(reopened.document, reopened.base);
      expect(sketch(strFromU8(unzipSync(again)['word/document.xml']!))).toEqual(shows);
    });
  }
});
