// One person's change over a paragraph break, with real editors and one room. A party's words and
// their Enter at the end of them, typed apart, are one card on every copy, as the editor alone
// reviews them (join 6); an undo and a redo of the Enter keep the copies as the room. A room
// opened from the saved Word file, where the words and the new mark are two revisions, shows the
// same cards, and the organiser's reject there decides them together on every copy.

import { afterEach, describe, expect, test } from 'bun:test';
import { orderedCards } from '../../decide.ts';
import { suggestionsOnlyPolicy } from '../../room/suggestions-only.ts';
import type { OrderedLocalRoom } from '../../client/local-room.ts';
import { bodyOf, docx, MATRIX_EXTRAS, MATRIX_ITEMS } from '../word-fixtures.ts';
import {
  caretAt,
  closeAll,
  editorXml,
  join,
  listXml,
  localRoom,
  ORGANISER,
  sameAsRoom,
  settle,
  surface,
  type Person,
} from './editor-harness.ts';

afterEach(closeAll);

const item = MATRIX_ITEMS.find((candidate) => candidate.key === 'textbox');
if (!item) {
  throw new Error('no text box item');
}

/** "Before the item." / "Alpha ￼ Omega." (a text box saying "Box text") / "After the item." */
const FILE = docx(bodyOf(item), MATRIX_EXTRAS);

function converged(room: OrderedLocalRoom, ...people: Person[]): void {
  for (const person of people) {
    expect({ who: person.name, refusals: person.refusals }).toEqual({
      who: person.name,
      refusals: [],
    });
    expect({ who: person.name, same: sameAsRoom(person, room) }).toEqual({
      who: person.name,
      same: true,
    });
    expect(editorXml(person)).toBe(listXml(person));
  }
}

/** How many suggestions each card of the room holds. */
const cardSizes = (room: OrderedLocalRoom): number[] =>
  orderedCards(room.room.document).map((card) => card.suggestions.length);

/** A new room opened from a person's saved file, with a party and the organiser in it. */
async function reopen(person: Person) {
  const saved = new Uint8Array(await person.editor.save());
  const room = localRoom(saved, { policy: suggestionsOnlyPolicy() });
  const bob = await join(room, 'Bob', { wordFile: saved });
  const owner = await join(room, 'Olive', { wordFile: saved, mode: 'edit', login: ORGANISER });
  return { room, bob, owner };
}

describe('a change over a paragraph break, with two editors in a room', () => {
  test("a party's words and their Enter: one card on every copy, and after a reopen", async () => {
    const room = localRoom(FILE, { policy: suggestionsOnlyPolicy() });
    const cy = await join(room, 'Cy', { wordFile: FILE });
    const ana = await join(room, 'Ana', { wordFile: FILE });
    const olive = await join(room, 'Olive', { wordFile: FILE, mode: 'edit', login: ORGANISER });

    // Cy's words at the end of "Before the item.", then his Enter after them, while Ana types
    // in the last paragraph
    caretAt(cy, 0, 16);
    surface(cy).insertPlainText(' Cy words');
    await settle();
    caretAt(cy, 0, 25);
    caretAt(ana, 2, 0);
    surface(cy).splitParagraph();
    surface(ana).insertPlainText('Ana ');
    await settle();
    converged(room, cy, ana, olive);
    expect(cardSizes(room)).toEqual([2, 1]);

    // Cy's undo takes his Enter back on every copy, and his redo gives the one card again
    surface(cy).undo();
    await settle();
    converged(room, cy, ana, olive);
    expect(cardSizes(room)).toEqual([1, 1]);
    surface(cy).redo();
    await settle();
    converged(room, cy, ana, olive);
    expect(cardSizes(room)).toEqual([2, 1]);

    // The saved file holds the words and the new mark as two revisions: still one card, and the
    // organiser's reject takes both on every copy
    const next = await reopen(ana);
    expect(cardSizes(next.room)).toEqual([2, 1]);
    const [card] = orderedCards(next.room.room.document);
    next.owner.handle.session.requestDecision(card?.id ?? '', 'rejected');
    await settle();
    converged(next.room, next.bob, next.owner);
    expect(cardSizes(next.room)).toEqual([1]);
    expect(editorXml(next.owner)).not.toContain('Cy words');
    expect(surface(next.owner).session.paragraphIds()).toHaveLength(3);
  });

  test("a party's two pasted paragraphs: one card in a room opened from the file", async () => {
    const room = localRoom(FILE, { policy: suggestionsOnlyPolicy() });
    const cy = await join(room, 'Cy', { wordFile: FILE });

    caretAt(cy, 2, 0);
    expect(surface(cy).pasteRich('Pasted.\nSecond.', '<p>Pasted.</p><p>Second.</p>')).toBe(true);
    await settle();
    converged(room, cy);
    expect(cardSizes(room)).toEqual([1]);

    const next = await reopen(cy);
    expect(cardSizes(next.room)).toEqual([2]);
    const [card] = orderedCards(next.room.room.document);
    next.owner.handle.session.requestDecision(card?.id ?? '', 'accepted');
    await settle();
    converged(next.room, next.bob, next.owner);
    expect(cardSizes(next.room)).toEqual([]);
    expect(editorXml(next.owner)).toContain('Second.');
  });
});
