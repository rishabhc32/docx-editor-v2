// A decision that removes a revision wrapper, a rejected insertion or an accepted deletion, with
// one half of a bookmark inside it. The bookmark covers words outside the wrapper too, so that
// half stays where the wrapper was, as an untracked deletion keeps a bookmark it covers only in
// part. Typing over a prompt inside a bookmark puts its end between two typed characters of one
// insertion, and a reject took the end away, so the bookmark had a start and no end.

import { describe, expect, test } from 'bun:test';
import { apply, part, xml } from './tracked-edit-fixture.ts';

const GRACE = { id: '1', author: 'Grace', date: '2026-01-02T03:04:05Z' };
const ATTRIBUTES = `w:id="1" w:author="Grace" w:date="2026-01-02T03:04:05Z"`;
const START = '<w:bookmarkStart w:id="7" w:name="mark"/>';
const END = '<w:bookmarkEnd w:id="7"/>';
const run = (text: string) => `<w:r><w:t>${text}</w:t></w:r>`;
const struck = (text: string) => `<w:r><w:delText>${text}</w:delText></w:r>`;

/** The paragraph's words and bookmark markers, in order. */
function sketch(body: string): string[] {
  const found = body.matchAll(/<w:(?:t|delText)>([^<]*)<|<w:(bookmarkStart|bookmarkEnd) /g);
  return [...found].map(([, text, marker]) => text ?? marker!);
}

describe('a decision that removes a wrapper holding half of a bookmark', () => {
  test("a rejected insertion keeps the bookmark's end that sits inside it", () => {
    const before = part(
      `<w:p>${run('A')}${START}<w:ins ${ATTRIBUTES}>${run('J')}${END}${run('o')}</w:ins>${run('B')}</w:p>`
    );
    const rejected = apply(before, { op: 'rejectRevision', revision: GRACE });
    expect(sketch(xml(rejected))).toEqual(['A', 'bookmarkStart', 'bookmarkEnd', 'B']);
  });

  test("an accepted deletion keeps the bookmark's start that sits inside it", () => {
    const before = part(
      `<w:p>${run('A')}<w:del ${ATTRIBUTES}>${struck('x')}${START}${struck('y')}</w:del>${run('B')}${END}</w:p>`
    );
    const accepted = apply(before, { op: 'acceptRevision', revision: GRACE });
    expect(sketch(xml(accepted))).toEqual(['A', 'bookmarkStart', 'B', 'bookmarkEnd']);
  });

  test('a bookmark wholly inside a rejected insertion goes with it', () => {
    const before = part(
      `<w:p>${run('A')}<w:ins ${ATTRIBUTES}>${START}${run('J')}${END}</w:ins>${run('B')}</w:p>`
    );
    const rejected = apply(before, { op: 'rejectRevision', revision: GRACE });
    expect(sketch(xml(rejected))).toEqual(['A', 'B']);
  });
});
