// An object whose text box shows another person's pending change, with real editors and one
// room. A host's move of the object is refused (its copy would carry the change as the mover's),
// and goes in once the change is decided; a party's deletion of the object is refused as nested,
// also when it was made before the party saw the change, and is a suggestion once the change is
// decided. Every copy ends as the room, and a save opens to the same cards.

import { afterEach, describe, expect, test } from 'bun:test';
import { storyParagraphs } from '../../../../store/package/story-blocks.ts';
import { textboxStoriesInPart } from '../../../../store/package/textbox-stories.ts';
import { openOrderedWordFile } from '../../client/open.ts';
import { orderedViewParagraph } from '../../compose/compose.ts';
import { orderedCards } from '../../decide.ts';
import { orderedPlaceAt } from '../../edits/places.ts';
import { isTextBoxStoryName } from '../../model/text-boxes.ts';
import { encodeOrderedClientMessage } from '../../protocol/codec.ts';
import { suggestionsOnlyPolicy } from '../../room/suggestions-only.ts';
import { testPerson } from '../test-persons.ts';
import { bodyOf, docx, MATRIX_EXTRAS, MATRIX_ITEMS } from '../word-fixtures.ts';
import {
  BODY,
  caretAt,
  closeAll,
  CODE,
  editorXml,
  HeldTransport,
  join,
  listXml,
  localRoom,
  ORGANISER,
  PARTY,
  ROOM,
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

/** Bob types " new" in the text box, after "Box", as a suggestion. */
async function bobTypesInBox(bob: Person): Promise<void> {
  const match = bob.editor.findMatches('Box text')[0];
  if (!match?.scope || match.scope.kind !== 'frame') {
    throw new Error('no text box match');
  }

  expect(surface(bob).setActiveScope(match.scope)).toBe(true);
  const [story] = textboxStoriesInPart(surface(bob).session.part());
  const paragraphId = story ? storyParagraphs(story.root)[0]?.id : undefined;
  if (paragraphId === undefined) {
    throw new Error('no text box paragraph');
  }

  surface(bob).setSelection({
    anchor: { paragraphId, offset: 3 },
    head: { paragraphId, offset: 3 },
  });
  surface(bob).insertPlainText(' new');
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

/** The organiser decides the one card of `author`. */
async function decide(
  room: OrderedLocalRoom,
  olive: Person,
  author: string,
  status: 'accepted' | 'rejected'
): Promise<void> {
  const doc = room.room.document;
  const card = orderedCards(doc).find((c) =>
    c.suggestions.some((id) => doc.suggestions.get(id)?.attribution.author === author)
  );
  if (!card) {
    throw new Error(`no card of ${author}`);
  }

  olive.handle.session.requestDecision(card.id, status);
  await settle();
}

/** The text of each text box a saved file opens to, and its pending suggestions' authors. */
async function reopened(person: Person): Promise<{ boxes: string[]; authors: string[] }> {
  const doc = openOrderedWordFile(new Uint8Array(await person.editor.save()), { file: 2 }).document;
  const boxes = [...doc.stories.keys()].filter(isTextBoxStoryName).map(
    (name) =>
      orderedViewParagraph(doc, name, 0)
        ?.chars.map((c) => c.ch)
        .join('') ?? ''
  );
  const authors = [...doc.suggestions.values()]
    .filter((s) => s.status === 'pending')
    .map((s) => s.attribution.author);
  return { boxes, authors: authors.sort() };
}

describe("an object whose text box shows another person's pending change", () => {
  test("a host's move of it is refused, and goes in once the change is decided", async () => {
    const room = localRoom(FILE, { policy: suggestionsOnlyPolicy() });
    const bob = await join(room, 'Bob', { wordFile: FILE });
    const olive = await join(room, 'Olive', { wordFile: FILE, mode: 'edit', login: ORGANISER });
    await bobTypesInBox(bob);

    // Cy's page sends a move of the object, as the room's wire has it (no editor gesture makes one)
    const cy = room.transport({ person: testPerson('Cy'), ...PARTY }).connect({
      open: () => {},
      close: () => {},
      message: () => {},
    });
    const hello = { v: 3, type: 'hello', room: ROOM, file: 1, last: 0, code: CODE } as const;
    cy.send(encodeOrderedClientMessage({ ...hello, namespace: 'cy-1' }));
    await settle(4);
    let n = 0;
    const sendMove = async () => {
      const view = orderedViewParagraph(room.room.document, BODY, 1);
      const after = orderedViewParagraph(room.room.document, BODY, 2);
      if (!view || !after) {
        throw new Error('no paragraphs');
      }

      const move = {
        v: 1,
        id: `cy-1:${++n}`,
        kind: 'move',
        part: BODY,
        mode: 'suggest',
        from: orderedPlaceAt(view, 6),
        to: orderedPlaceAt(view, 7),
        place: orderedPlaceAt(after, 0),
      } as const;
      cy.send(encodeOrderedClientMessage({ v: 3, type: 'changes', changes: [move] }));
      await settle();
    };

    const order = room.room.order;
    await sendMove();
    expect(room.room.order).toBe(order);
    converged(room, bob, olive);
    expect((await reopened(olive)).authors).toEqual(['Bob']);

    // Bob's change rejected, the move goes in on every copy, and its copy holds no change of Bob's
    await decide(room, olive, 'Bob', 'rejected');
    await sendMove();
    expect(room.room.order).toBe(order + 2);
    converged(room, bob, olive);
    for (const person of [bob, olive]) {
      expect(editorXml(person)).not.toMatch(/<w:txbxContent>(?:(?!<\/w:txbxContent>).)*<w:ins /s);
      expect(await reopened(person)).toEqual({ boxes: ['Box text', 'Box text'], authors: ['Cy'] });
    }

    // Its reject gives the file back on every copy
    await decide(room, olive, 'Cy', 'rejected');
    converged(room, bob, olive);
    expect(await reopened(bob)).toEqual({ boxes: ['Box text'], authors: [] });
  });

  test("a party's deletion of it is refused as nested, also one made before the change arrived", async () => {
    const room = localRoom(FILE, { policy: suggestionsOnlyPolicy() });
    const held = new HeldTransport(room.transport({ person: testPerson('Cy'), ...PARTY }));
    const bob = await join(room, 'Bob', { wordFile: FILE });
    const cy = await join(room, 'Cy', { wordFile: FILE, transport: held });
    const olive = await join(room, 'Olive', { wordFile: FILE, mode: 'edit', login: ORGANISER });

    // Cy deletes the object before Bob's typing reaches Cy's copy: the room refuses it, and Cy's
    // copy takes it back and shows Bob's typing
    held.held = true;
    await bobTypesInBox(bob);
    caretAt(cy, 1, 6, 7);
    surface(cy).deleteBackward();
    await settle();
    held.held = false;
    held.release();
    await settle();
    expect(cy.refusals.map((r) => `${r.code}/${r.reason ?? ''}`)).toEqual([
      'ordered-refused/nested',
    ]);
    cy.refusals.length = 0;
    converged(room, bob, cy, olive);
    expect((await reopened(cy)).boxes).toEqual(['Box new text']);

    // Seen, it is refused the same way
    caretAt(cy, 1, 6, 7);
    surface(cy).deleteBackward();
    await settle();
    expect(cy.refusals.map((r) => `${r.code}/${r.reason ?? ''}`)).toEqual([
      'ordered-refused/nested',
    ]);
    cy.refusals.length = 0;
    converged(room, bob, cy, olive);

    // Bob's change accepted, Cy's deletion is a suggestion on every copy, and both ways decide
    await decide(room, olive, 'Bob', 'accepted');
    caretAt(cy, 1, 6, 7);
    surface(cy).deleteBackward();
    await settle();
    converged(room, bob, cy, olive);
    expect(await reopened(olive)).toEqual({ boxes: ['Box new text'], authors: ['Cy'] });
    await decide(room, olive, 'Cy', 'rejected');
    converged(room, bob, cy, olive);
    expect(await reopened(bob)).toEqual({ boxes: ['Box new text'], authors: [] });
  });
});
