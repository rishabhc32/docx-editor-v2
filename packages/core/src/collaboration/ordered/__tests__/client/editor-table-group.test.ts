// A party's change, or the organiser's suggestion, and another person's pending row deletion or
// words that one holds the other, with real editors and one room. The engine decides a struck
// row with everything in it, so no card could be decided alone: the room refuses the change by
// name, its editor takes it back, every copy shows the same, and the organiser decides the other
// person's card both ways.

import { afterEach, describe, expect, test } from 'bun:test';
import { orderedCards } from '../../decide.ts';
import { suggestionsOnlyPolicy } from '../../room/suggestions-only.ts';
import type { OrderedLocalRoom } from '../../client/local-room.ts';
import { testPerson } from '../test-persons.ts';
import {
  closeAll,
  editorTexts,
  HeldTransport,
  join,
  localRoom,
  ORGANISER,
  PARTY,
  settle,
  surface,
  type Person,
} from './editor-harness.ts';
import { reviewTestModule } from './review-module.ts';
import { caretIn, converged, gridOf, TABLE_FILE, tableCommand } from './tables-harness.ts';

afterEach(closeAll);

const review = reviewTestModule();

/** Two parties and the organiser, in a room with the suggestions-only policy. */
async function people() {
  const room = localRoom(TABLE_FILE, { policy: suggestionsOnlyPolicy() });
  const ana = await join(room, 'Ana', { wordFile: TABLE_FILE, review });
  const ben = await join(room, 'Ben', { wordFile: TABLE_FILE, review });
  const olive = await join(room, 'Olive', {
    wordFile: TABLE_FILE,
    mode: 'edit',
    login: ORGANISER,
    review,
  });
  return { room, ana, ben, olive };
}

/** The person's refusals by reason, then none. */
function refused(person: Person): string[] {
  const reasons = person.refusals.map((r) => `${r.code}/${r.reason ?? ''}`);
  person.refusals.length = 0;
  return reasons;
}

/** The organiser decides Ben's one card. */
async function decideBen(room: OrderedLocalRoom, olive: Person, status: 'accepted' | 'rejected') {
  const doc = room.room.document;
  const cards = orderedCards(doc).filter((card) =>
    card.suggestions.some((id) => doc.suggestions.get(id)?.attribution.author === 'Ben')
  );
  expect(cards.map((card) => card.suggestions.length)).toEqual([1]);
  olive.handle.session.requestDecision(cards[0]!.id, status);
  await settle();
  expect(orderedCards(doc)).toEqual([]);
}

describe('a change and another person’s struck row or words in it', () => {
  for (const status of ['accepted', 'rejected'] as const) {
    test(`a row deletion over their words: refused, their card ${status}`, async () => {
      const { room, ana, ben, olive } = await people();
      caretIn(ben, '100', 3);
      surface(ben).type('0');
      await settle();
      caretIn(ana, '1000');
      expect(tableCommand(ana, { type: 'deleteRow' }).ok).toBe(true);
      await settle();
      expect(refused(ana)).toEqual(['ordered-refused/nested']);
      converged(room, ana, ben, olive);
      expect(editorTexts(olive)).toContain('1000');

      await decideBen(room, olive, status);
      converged(room, ana, ben, olive);
      expect(editorTexts(olive)).toContain(status === 'accepted' ? '1000' : '100');
    });

    test(`the organiser's suggested row deletion over their words: refused, their card ${status}`, async () => {
      const { room, ana, ben, olive } = await people();
      caretIn(ben, '100', 3);
      surface(ben).type('0');
      await settle();
      olive.editor.setMode('suggesting');
      caretIn(olive, '1000');
      expect(tableCommand(olive, { type: 'deleteRow' }).ok).toBe(true);
      await settle();
      expect(refused(olive)).toEqual(['ordered-refused/nested']);
      converged(room, ana, ben, olive);
      expect(editorTexts(olive)).toContain('1000');

      await decideBen(room, olive, status);
      converged(room, ana, ben, olive);
      expect(editorTexts(olive)).toContain(status === 'accepted' ? '1000' : '100');
    });

    test(`words in their struck row: refused, their row deletion ${status}`, async () => {
      const { room, ana, ben, olive } = await people();
      caretIn(ben, '100');
      expect(tableCommand(ben, { type: 'deleteRow' }).ok).toBe(true);
      await settle();
      caretIn(ana, '5', 1);
      surface(ana).type('0');
      await settle();
      expect(refused(ana)).toEqual(['ordered-refused/nested']);
      converged(room, ana, ben, olive);
      expect(editorTexts(olive)).toContain('5');

      await decideBen(room, olive, status);
      converged(room, ana, ben, olive);
      expect(editorTexts(olive).includes('100')).toBe(status === 'rejected');
    });
  }

  // Ben's words reach the room after Ana's column deletion, in a cell of hers
  test('words typed in a column another person deletes at the same time: refused', async () => {
    const room = localRoom(TABLE_FILE, { policy: suggestionsOnlyPolicy() });
    const ana = await join(room, 'Ana', { wordFile: TABLE_FILE, review });
    const held = new HeldTransport(room.transport({ person: testPerson('Ben'), ...PARTY }));
    const ben = await join(room, 'Ben', { wordFile: TABLE_FILE, transport: held, review });
    const olive = await join(room, 'Olive', {
      wordFile: TABLE_FILE,
      mode: 'edit',
      login: ORGANISER,
      review,
    });
    held.held = true;
    caretIn(ana, 'Rate');
    tableCommand(ana, { type: 'deleteColumn' });
    caretIn(ben, 'Rate', 4);
    surface(ben).insertPlainText(' per year');
    await settle();
    held.held = false;
    held.release();
    await settle();
    expect(refused(ben)).toEqual(['ordered-refused/nested']);
    converged(room, ana, ben, olive);
    expect(editorTexts(olive)).toContain('Rate');
    expect(
      olive.editor.exec({ type: 'resolveAllReviewChanges', action: 'accept', scope: 'document' }).ok
    ).toBe(true);
    await settle();
    converged(room, ana, ben, olive);
    expect(editorTexts(olive).some((text) => text.startsWith('Rate'))).toBe(false);
    expect(gridOf(olive)).toEqual([6000, 3000]);
  });
});
