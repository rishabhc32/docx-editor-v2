// Text typed beside a point bookmark at the edge of a link or an inline control, by the
// organiser directly and by a party as a suggestion, in a room and in the editor alone. The
// bookmark stays in the container that holds it: text that lands before the container leaves it
// there, and text typed at the container's start follows it inside (the engine's rule at a point
// bookmark). Before, the editor alone moved the bookmark out of the link or control, past the
// typed text, where the room kept it.

import { afterEach, describe, expect, test } from 'bun:test';
import { openOrderedWordFile } from '../../client/open.ts';
import { checkEveryCard, checkFold, mediaStore } from '../fold-check.ts';
import { docx, p, t } from '../word-fixtures.ts';
import { closeAll } from './editor-harness.ts';
import { exportedRoom, sameAsAlone, select, storyAsRead, type Act } from './links-harness.ts';

afterEach(closeAll);

const POINT = '<w:bookmarkStart w:id="7" w:name="mark"/><w:bookmarkEnd w:id="7"/>';
const control = (content: string) =>
  `<w:sdt><w:sdtPr><w:id w:val="5"/></w:sdtPr><w:sdtContent>${content}</w:sdtContent></w:sdt>`;
const link = (content: string) => `<w:hyperlink w:anchor="x">${content}</w:hyperlink>`;

/** Each shape: its paragraph, where the caret goes, and the words and marks after one key. */
const SHAPES = [
  {
    name: 'a control that holds only the bookmark',
    body: t('Name: ') + control(POINT) + t(' after'),
    at: 6,
    typed: 'Name: X<[]> after',
  },
  {
    name: "the bookmark at a link's start",
    body: t('Name: ') + link(POINT + t('Jo')) + t(' after'),
    at: 6,
    typed: 'Name: X<[]Jo> after',
  },
  {
    name: "the bookmark at a control's start",
    body: t('Name: ') + control(POINT + t('Jo')) + t(' after'),
    at: 6,
    typed: 'Name: <[]XJo> after',
  },
  {
    name: "the bookmark at a control's end",
    body: t('Name: ') + control(t('Jo') + POINT) + t(' after'),
    at: 8,
    typed: 'Name: <Jo[]X> after',
  },
] as const;

/** The paragraph's words, bookmark markers (`[`, `]`) and container edges (`<`, `>`). */
function sketch(story: string): string {
  const found = story.matchAll(
    /<w:t(?: [^>]*)?>([^<]*)<|<w:(bookmarkStart|bookmarkEnd)|<(w:sdtContent|w:hyperlink)[ >/]|<\/(w:sdtContent|w:hyperlink)>/g
  );
  return [...found]
    .map(([whole, text, marker, open]) =>
      text !== undefined
        ? text
        : marker !== undefined
          ? marker === 'bookmarkStart'
            ? '['
            : ']'
          : open !== undefined
            ? whole.endsWith('/')
              ? '<>'
              : '<'
            : '>'
    )
    .join('');
}

describe('text typed beside a point bookmark at the edge of a link or a control', () => {
  for (const shape of SHAPES) {
    for (const mode of ['edit', 'suggesting'] as const) {
      test(`${shape.name}, ${mode === 'edit' ? 'the organiser' : 'a party'}: the bookmark stays in it`, async () => {
        const file = docx(p(shape.body));
        const typeOne: Act = (editor) => {
          select(editor, 0, shape.at);
          editor.surface?.type('X');
          return { ok: editor.surface?.state().lastRejection === null };
        };
        const { room } = await sameAsAlone(file, mode, [typeOne]);
        expect(sketch(storyAsRead(exportedRoom(room, file)))).toBe(shape.typed);

        const { base } = openOrderedWordFile(file, { file: 1 });
        const label = `${shape.name}, ${mode}`;
        await checkFold(room.room.document, base, mediaStore(base), label);
        expect(await checkEveryCard(room.room.document, base, mediaStore(base), label)).toBe(
          mode === 'edit' ? 0 : 1
        );
      });
    }
  }
});
