// A party's new row above another person's struck row that starts a vertical merge, with real
// editors and one room. The organiser accepts or rejects the new row alone, as the editor alone
// decides it; the struck row and its merge stay, every copy shows the same, and what the editors
// save reopens as the room's document.
//
// The room once refused the reject (`engine-refused`, `incomplete-group`): the engine planned the
// struck row's merge start with the new row, though removing the new row leaves that cell alone.

import { afterEach, describe, expect, test } from 'bun:test';
import { canonicalOoxmlFingerprint } from '../../../../store/package/ooxml-tree.ts';
import { openOrderedWordFile } from '../../client/open.ts';
import { composeOrderedPart } from '../../compose/compose.ts';
import { suggestionsOnlyPolicy } from '../../room/suggestions-only.ts';
import {
  closeAll,
  join,
  localRoom,
  ORGANISER,
  settle,
  surface,
  type Editor,
} from './editor-harness.ts';
import { reviewTestModule } from './review-module.ts';
import {
  alone,
  caretIn,
  comparedBody,
  converged,
  MERGED_FILE,
  tableCommand,
} from './tables-harness.ts';

afterEach(closeAll);

const review = reviewTestModule();

/** The key of `author`'s row card in an editor's review list. */
const rowCard = (editor: Editor, author: string): string =>
  editor
    .getReviewItems()
    .find(
      (card) =>
        card.kind === 'revision' &&
        card.revisionKind === 'structural' &&
        card.item.author === author
    )?.key ?? '';

/** Accept or reject `author`'s row card on an editor. */
const decideRow = (editor: Editor, author: string, decision: 'accept' | 'reject'): void => {
  const key = rowCard(editor, author);
  const done = decision === 'accept' ? editor.acceptReviewItem(key) : editor.rejectReviewItem(key);
  expect(done.ok).toBe(true);
};

describe("a party's new row above another person's struck merge start", () => {
  for (const decision of ['accept', 'reject'] as const) {
    test(`the organiser's ${decision} decides the new row alone`, async () => {
      const room = localRoom(MERGED_FILE, { policy: suggestionsOnlyPolicy() });
      const ana = await join(room, 'Ana', { wordFile: MERGED_FILE, review });
      const ben = await join(room, 'Ben', { wordFile: MERGED_FILE, review });
      const olive = await join(room, 'Olive', {
        wordFile: MERGED_FILE,
        mode: 'edit',
        login: ORGANISER,
        review,
      });

      // Ben strikes the row that starts the merge of "105"; Ana adds a row above it
      ben.editor.setMode('suggesting');
      caretIn(ben, '100');
      expect(tableCommand(ben, { type: 'deleteRow' }).ok).toBe(true);
      await settle();
      ana.editor.setMode('suggesting');
      caretIn(ana, 'Fee and rate');
      expect(tableCommand(ana, { type: 'insertRow', where: 'below' }).ok).toBe(true);
      await settle();
      converged(room, ana, ben, olive);

      const suggested = new Uint8Array(await olive.editor.save());
      const expected = alone(
        { author: 'Olive', mode: 'edit', review, file: suggested },
        (_, editor) => decideRow(editor, 'Ana', decision)
      );
      decideRow(olive.editor, 'Ana', decision);
      await settle();
      converged(room, ana, ben, olive);
      expect(comparedBody(surface(olive).session.part())).toBe(expected);
      expect(rowCard(olive.editor, 'Ben')).not.toBe('');
      expect(rowCard(olive.editor, 'Ana')).toBe('');

      const fingerprint = (doc: typeof room.room.document) =>
        canonicalOoxmlFingerprint(composeOrderedPart(doc, '/word/document.xml').part);
      const saved = new Uint8Array(await ana.editor.save());
      expect(fingerprint(openOrderedWordFile(saved, { file: 2 }).document)).toBe(
        fingerprint(room.room.document)
      );
    });
  }
});
