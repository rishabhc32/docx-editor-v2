// A revision inside another one, with real editors and one room. A text box's words are inside
// their object's run, so the engine decides them with the object's insertion, deletion or move.
// A party's words in the text box of an object they struck are on the deletion's card on every
// copy, in the saved file too, and the card decides them together; an undo and a redo of the words
// keep the copies as the room. The organiser's suggestion that the engine would decide with a
// party's, on no card, is refused as nested, in either order. The organiser's paste in a party's
// new cell is on the party's card on every copy, and in a room opened from the saved file, where
// the paste's words and new paragraph mark are two revisions.

import { afterEach, describe, expect, test } from 'bun:test';
import { storyParagraphs } from '../../../../store/package/story-blocks.ts';
import { textboxStoriesInPart } from '../../../../store/package/textbox-stories.ts';
import { openOrderedWordFile } from '../../client/open.ts';
import { orderedViewParagraph } from '../../compose/compose.ts';
import { orderedCards } from '../../decide.ts';
import { isTextBoxStoryName } from '../../model/text-boxes.ts';
import { suggestionsOnlyPolicy } from '../../room/suggestions-only.ts';
import { bodyOf, docx, MATRIX_EXTRAS, MATRIX_ITEMS } from '../word-fixtures.ts';
import { tableCommand, TABLE_FILE } from './tables-harness.ts';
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
import type { OrderedLocalRoom } from '../../client/local-room.ts';

afterEach(closeAll);

const item = MATRIX_ITEMS.find((candidate) => candidate.key === 'textbox');
if (!item) {
  throw new Error('no text box item');
}

/** "Before the item." / "Alpha ￼ Omega." (a text box saying "Box text") / "After the item." */
const FILE = docx(bodyOf(item), MATRIX_EXTRAS);

/** A person types " new" after "Box" in the object's text box, as a suggestion. */
async function typeInBox(person: Person): Promise<void> {
  const match = person.editor.findMatches('Box')[0];
  if (!match?.scope || match.scope.kind !== 'frame') {
    throw new Error('no text box match');
  }

  const scope = match.scope;
  expect(surface(person).setActiveScope(scope)).toBe(true);
  const story = textboxStoriesInPart(surface(person).session.part()).find(
    (candidate) => candidate.root.id === scope.id
  );
  const paragraphId = story ? storyParagraphs(story.root)[0]?.id : undefined;
  if (paragraphId === undefined) {
    throw new Error('no text box paragraph');
  }

  surface(person).setSelection({
    anchor: { paragraphId, offset: 3 },
    head: { paragraphId, offset: 3 },
  });
  surface(person).insertPlainText(' new');
  await settle();
}

/** A person strikes the object, "￼" in "Alpha ￼ Omega.". */
async function strikeObject(person: Person): Promise<void> {
  caretAt(person, 1, 6, 7);
  surface(person).deleteBackward();
  await settle();
}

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

/** The refusals a person's copy heard, as `code/reason`, then forgotten. */
function refusalsOf(person: Person): string[] {
  const out = person.refusals.map((r) => `${r.code}/${r.reason ?? ''}`);
  person.refusals.length = 0;
  return out;
}

/** How many suggestions each card of the room holds. */
const cardSizes = (room: OrderedLocalRoom): number[] =>
  orderedCards(room.room.document).map((card) => card.suggestions.length);

/** What a person's saved file opens to: the text box's words and its cards' sizes. */
async function reopened(person: Person): Promise<{ box: string; cards: number[] }> {
  const doc = openOrderedWordFile(new Uint8Array(await person.editor.save()), { file: 2 }).document;
  const [name = ''] = [...doc.stories.keys()].filter(isTextBoxStoryName);
  const box =
    orderedViewParagraph(doc, name, 0)
      ?.chars.map((c) => c.ch)
      .join('') ?? '';
  return { box, cards: orderedCards(doc).map((card) => card.suggestions.length) };
}

describe('a revision inside another one, with two editors in a room', () => {
  test("a party's words in their struck object's text box: one card on every copy", async () => {
    const room = localRoom(FILE, { policy: suggestionsOnlyPolicy() });
    const cy = await join(room, 'Cy', { wordFile: FILE });
    const bob = await join(room, 'Bob', { wordFile: FILE });
    const olive = await join(room, 'Olive', { wordFile: FILE, mode: 'edit', login: ORGANISER });

    await strikeObject(cy);
    await typeInBox(cy);
    converged(room, cy, bob, olive);
    expect(cardSizes(room)).toEqual([2]);
    expect(await reopened(bob)).toEqual({ box: 'Box new text', cards: [2] });

    // Cy's undo takes his words back on every copy, and his redo gives the one card again
    surface(cy).undo();
    await settle();
    converged(room, cy, bob, olive);
    expect(cardSizes(room)).toEqual([1]);
    surface(cy).redo();
    await settle();
    converged(room, cy, bob, olive);
    expect(cardSizes(room)).toEqual([2]);

    // The organiser's reject of the card keeps the object and drops the words, on every copy
    olive.handle.session.requestDecision(orderedCards(room.room.document)[0]?.id ?? '', 'rejected');
    await settle();
    converged(room, cy, bob, olive);
    expect(cardSizes(room)).toEqual([]);
    expect(await reopened(olive)).toEqual({ box: 'Box text', cards: [] });
  });

  test("the organiser's suggestion in or over a party's words is nested, in either order", async () => {
    for (const order of ['strike first', 'words first'] as const) {
      const room = localRoom(FILE, { policy: suggestionsOnlyPolicy() });
      const cy = await join(room, 'Cy', { wordFile: FILE });
      const olive = await join(room, 'Olive', {
        wordFile: FILE,
        mode: 'suggesting',
        login: ORGANISER,
      });

      // Her words in the text box of the object Cy struck, or her strike over his words there
      if (order === 'strike first') {
        await strikeObject(cy);
        await typeInBox(olive);
      } else {
        await typeInBox(cy);
        await strikeObject(olive);
      }

      expect([order, refusalsOf(olive)]).toEqual([order, ['ordered-refused/nested']]);
      converged(room, cy, olive);
      const box = order === 'strike first' ? 'Box text' : 'Box new text';
      expect([order, await reopened(olive)]).toEqual([order, { box, cards: [1] }]);
    }
  });

  test("the organiser's paste in a party's new cell: one card, also in a room opened from the file", async () => {
    const room = localRoom(TABLE_FILE, { policy: suggestionsOnlyPolicy() });
    const cy = await join(room, 'Cy', { wordFile: TABLE_FILE });
    const olive = await join(room, 'Olive', {
      wordFile: TABLE_FILE,
      mode: 'suggesting',
      login: ORGANISER,
    });

    // Cy's new column right of "Fee", Cy's words in its first cell, the organiser's paste in them
    caretAt(cy, 1, 0);
    expect(tableCommand(cy, { type: 'insertColumn', where: 'right' }).ok).toBe(true);
    await settle();
    caretAt(cy, 2, 0);
    surface(cy).insertPlainText('Col words');
    await settle();
    caretAt(olive, 2, 3);
    expect(surface(olive).pasteRich('Q\nR', '<p>Q</p><p>R</p>')).toBe(true);
    await settle();
    converged(room, cy, olive);
    expect(cardSizes(room)).toEqual([3]);
    surface(olive).undo();
    await settle();
    converged(room, cy, olive);
    expect(cardSizes(room)).toEqual([2]);
    surface(olive).redo();
    await settle();
    converged(room, cy, olive);
    expect(cardSizes(room)).toEqual([3]);

    // The saved file holds the paste's words and new mark as two revisions: still one card
    const saved = new Uint8Array(await olive.editor.save());
    const next = localRoom(saved, { policy: suggestionsOnlyPolicy() });
    const bob = await join(next, 'Bob', { wordFile: saved });
    const owner = await join(next, 'Olive', { wordFile: saved, mode: 'edit', login: ORGANISER });
    expect(cardSizes(next)).toEqual([4]);
    owner.handle.session.requestDecision(orderedCards(next.room.document)[0]?.id ?? '', 'rejected');
    await settle();
    converged(next, bob, owner);
    expect(cardSizes(next)).toEqual([]);
    expect(editorXml(owner)).not.toContain('Col words');
  });
});
