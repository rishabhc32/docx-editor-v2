// A paste over a control's prompt that holds a bookmark, or the end of one: a line into an inline
// prompt, and one or two lines into a block prompt. The paste takes the prompt's place inside the
// marks around its words, as a value and typed words do (`valueContent`), so the bookmark covers
// the pasted content; a tracked paste keeps the mark outside its insertion. The organiser's paste
// is direct, a party's one insertion, and the room saves what the editor alone saves. Before, the
// editor alone put the paste after the bookmark's end, where the room put it before.

import { afterEach, describe, expect, test } from 'bun:test';
import { openOrderedWordFile } from '../../client/open.ts';
import { suggestionsOnlyPolicy } from '../../room/suggestions-only.ts';
import { checkEveryCard, checkFold, mediaStore } from '../fold-check.ts';
import { docx, p, t } from '../word-fixtures.ts';
import {
  caretAt,
  closeAll,
  join,
  localRoom,
  ORGANISER,
  settle,
  surface,
} from './editor-harness.ts';
import { alone, exportedRoom, storyAsRead } from './links-harness.ts';
import { copiedBetween } from './paste-harness.ts';
import { reviewTestModule } from './review-module.ts';

afterEach(closeAll);

const review = reviewTestModule();
const FACE = '<w:rStyle w:val="PlaceholderText"/>';
const START = '<w:bookmarkStart w:id="7" w:name="mark"/>';
const END = '<w:bookmarkEnd w:id="7"/>';

/** Word's source: bold "XX", then "y"; then "z" and "y". */
const SOURCE = docx(p(t('XX', '<w:b/>') + t('y')) + p(t('z') + t('y')));

/** Word's prompt, with `mid` in place of "or tap her". */
const words = (mid: string) => t('Click ', FACE) + mid + t('e to enter text.', FACE);
const sdt = (id: number, content: string) =>
  `<w:sdt><w:sdtPr><w:id w:val="${id}"/><w:showingPlcHdr/></w:sdtPr><w:sdtContent>${content}</w:sdtContent></w:sdt>`;
const inline = (mid: string, before = '') =>
  docx(p(before + t('Prompt: ') + sdt(5, words(mid)) + t(' After.')) + p(t('Next.')));
const block = (mid: string, before = '') =>
  docx(p(before + t('Before.')) + sdt(6, p(words(mid))) + p(t('After.')));

const WHOLE = START + t('or tap her', FACE) + END;
const ENDS = t('or tap her', FACE) + END;

/** Each shape: its file, the caret's paragraph and offset, and the body after one line, two. */
const SHAPES = [
  {
    name: 'a bookmark in an inline prompt',
    file: inline(WHOLE),
    at: [0, 10],
    pasted: ['Prompt: <[XX]> After.|Next.', 'Prompt: <[XXy z]> After.|Next.'],
  },
  {
    name: "a bookmark's end in an inline prompt",
    file: inline(ENDS, START),
    at: [0, 10],
    pasted: ['[Prompt: <XX]> After.|Next.', '[Prompt: <XXy z]> After.|Next.'],
  },
  {
    name: 'a bookmark in a block prompt',
    file: block(WHOLE),
    at: [1, 3],
    pasted: ['Before.|<[XX]>After.', 'Before.|<[XXy|z]>After.'],
  },
  {
    name: "a bookmark's end in a block prompt",
    file: block(ENDS, START),
    at: [1, 3],
    pasted: ['[Before.|<XX]>After.', '[Before.|<XXy|z]>After.'],
  },
] as const;

/**
 * The body's words, bookmark markers (`[`, `]`), control edges (`<`, `>`) and paragraph ends (`|`,
 * none at a control's edge).
 */
function sketch(story: string): string {
  const found = story.matchAll(
    /<w:t(?: [^>]*)?>([^<]*)<|<w:(bookmarkStart|bookmarkEnd)|<(w:sdtContent)>|<\/(w:sdtContent|w:p)>/g
  );
  const out = [...found].map(([, text, marker, open, close]) =>
    text !== undefined
      ? text
      : marker !== undefined
        ? marker === 'bookmarkStart'
          ? '['
          : ']'
        : open !== undefined
          ? '<'
          : close === 'w:p'
            ? '|'
            : '>'
  );
  return out.join('').replace(/\|$/, '').replace(/\|>/g, '>').replace(/<\|/g, '<');
}

describe('a paste over a prompt that holds a bookmark', () => {
  for (const shape of SHAPES) {
    for (const party of [false, true]) {
      test(`${shape.name}, ${party ? 'a party' : 'the organiser'}: the bookmark covers the paste`, async () => {
        for (const [k, copied] of [
          copiedBetween(0, 0, 2, SOURCE),
          copiedBetween(0, 1, 1, SOURCE),
        ].entries()) {
          const { file } = shape;
          const [paragraph, offset] = shape.at;
          const room = localRoom(file, { policy: suggestionsOnlyPolicy() });
          const olive = await join(room, 'Olive', {
            mode: 'edit',
            login: ORGANISER,
            review,
            wordFile: file,
          });
          const ana = await join(room, 'Ana', { review, wordFile: file });
          const who = party ? ana : olive;
          caretAt(who, paragraph, offset);
          expect(surface(who).pasteRich(copied.text, copied.html)).toBe(true);
          await settle(16);
          expect(who.refusals).toEqual([]);

          const saved = storyAsRead(exportedRoom(room, file));
          const editorAlone = await alone(
            file,
            party ? 'Ana' : 'Olive',
            party ? 'suggesting' : 'edit',
            (editor) => {
              const s = editor.surface!;
              const id = s.session.paragraphIds()[paragraph]!;
              s.setSelection({
                anchor: { paragraphId: id, offset },
                head: { paragraphId: id, offset },
              });
              s.pasteRich(copied.text, copied.html);
            },
            review
          );
          expect(saved).toBe(storyAsRead(editorAlone));
          expect(sketch(saved)).toBe(shape.pasted[k]);

          const { base } = openOrderedWordFile(file, { file: 1 });
          const label = `${shape.name}, ${k + 1} line(s)`;
          await checkFold(room.room.document, base, mediaStore(base), label);
          expect(await checkEveryCard(room.room.document, base, mediaStore(base), label)).toBe(
            party ? 1 : 0
          );
          closeAll();
        }
      });
    }
  }
});
