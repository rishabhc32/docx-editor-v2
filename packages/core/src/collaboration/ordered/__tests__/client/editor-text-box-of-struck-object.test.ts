// Typing in the text box of an object that another person's pending suggestion holds, with real
// editors and one room. In an object another person struck (a deletion, a move's source), the
// words would go inside their deletion, and an accept of it would take them away undecided: the
// room refuses them as nested, also when typed before the deletion reached the typist's copy, and
// takes them once the deletion is rejected. Another person's format or paragraph change in a
// move's source is nested too: the engine decides it with the move, and no card holds both. In
// the moved copy's text box it joins the move's card, and so do the mover's own words. Every copy
// ends as the room, and a save opens to the same cards.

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
import { exec } from './format-harness.ts';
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

/** Select `[start, end)` of the first paragraph of the text box that `which` finds. */
function selectInBox(person: Person, which: number, start: number, end = start): void {
  const match = person.editor.findMatches('Box')[which];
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
    anchor: { paragraphId, offset: start },
    head: { paragraphId, offset: end },
  });
}

/** A person types " new" after "Box" in the text box that `which` finds, as a suggestion. */
async function typeInBox(person: Person, which = 0): Promise<void> {
  selectInBox(person, which, 3);
  surface(person).insertPlainText(' new');
  await settle();
}

/** A person's bold on "Box", and centring of its paragraph, in the text box `which` finds. */
async function formatInBox(person: Person, which: number): Promise<void> {
  for (const command of [
    { type: 'toggleMark', mark: 'bold' },
    { type: 'setAlignment', align: 'center' },
  ]) {
    selectInBox(person, which, 0, 3);
    exec(person.editor, command);
    await settle();
  }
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

/**
 * The text of each text box a saved file opens to, and the authors with pending suggestions. The
 * file writes the mover's words in the copy as a `w:ins` of their own in the text box, so they
 * open as a suggestion apart from the move.
 */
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
  return { boxes, authors: [...new Set(authors)].sort() };
}

describe("typing in the text box of an object another person's pending suggestion holds", () => {
  test('in an object another person struck: nested, also before the strike was seen', async () => {
    const room = localRoom(FILE, { policy: suggestionsOnlyPolicy() });
    const held = new HeldTransport(room.transport({ person: testPerson('Bob'), ...PARTY }));
    const bob = await join(room, 'Bob', { wordFile: FILE, transport: held });
    const cy = await join(room, 'Cy', { wordFile: FILE });
    const olive = await join(room, 'Olive', { wordFile: FILE, mode: 'edit', login: ORGANISER });

    // Bob types before Cy's deletion of the object reaches Bob's copy: the room refuses it, and
    // Bob's copy takes it back and shows Cy's deletion
    held.held = true;
    caretAt(cy, 1, 6, 7);
    surface(cy).deleteBackward();
    await settle();
    await typeInBox(bob);
    held.held = false;
    held.release();
    await settle();
    expect(refusalsOf(bob)).toEqual(['ordered-refused/nested']);
    converged(room, bob, cy, olive);
    expect(await reopened(bob)).toEqual({ boxes: ['Box text'], authors: ['Cy'] });

    // Seen, it is refused the same way
    await typeInBox(bob);
    expect(refusalsOf(bob)).toEqual(['ordered-refused/nested']);
    converged(room, bob, cy, olive);

    // Cy's deletion rejected, Bob's typing is a suggestion on every copy, and both ways decide
    await decide(room, olive, 'Cy', 'rejected');
    await typeInBox(bob);
    converged(room, bob, cy, olive);
    expect(await reopened(olive)).toEqual({ boxes: ['Box new text'], authors: ['Bob'] });
    await decide(room, olive, 'Bob', 'rejected');
    converged(room, bob, cy, olive);
    expect(await reopened(cy)).toEqual({ boxes: ['Box text'], authors: [] });
  });

  test("a move's source: nested for another person; the mover's words join the copy", async () => {
    const room = localRoom(FILE, { policy: suggestionsOnlyPolicy() });
    const bob = await join(room, 'Bob', { wordFile: FILE });
    const cy = await join(room, 'Cy', { wordFile: FILE });
    const olive = await join(room, 'Olive', { wordFile: FILE, mode: 'edit', login: ORGANISER });

    // Cy's page sends a move of the object, as the room's wire has it (no editor gesture makes one)
    const wire = room.transport({ person: testPerson('Cy'), ...PARTY }).connect({
      open: () => {},
      close: () => {},
      message: () => {},
    });
    const hello = { v: 3, type: 'hello', room: ROOM, file: 1, last: 0, code: CODE } as const;
    wire.send(encodeOrderedClientMessage({ ...hello, namespace: 'cy-9' }));
    await settle(4);
    const view = orderedViewParagraph(room.room.document, BODY, 1);
    const after = orderedViewParagraph(room.room.document, BODY, 2);
    if (!view || !after) {
      throw new Error('no paragraphs');
    }

    const move = {
      v: 1,
      id: 'cy-9:1',
      kind: 'move',
      part: BODY,
      mode: 'suggest',
      from: orderedPlaceAt(view, 6),
      to: orderedPlaceAt(view, 7),
      place: orderedPlaceAt(after, 0),
    } as const;
    wire.send(encodeOrderedClientMessage({ v: 3, type: 'changes', changes: [move] }));
    await settle();
    converged(room, bob, cy, olive);

    // Bob's typing in the struck source is nested; Cy's in the copy joins the move
    await typeInBox(bob, 0);
    expect(refusalsOf(bob)).toEqual(['ordered-refused/nested']);
    await typeInBox(cy, 1);
    converged(room, bob, cy, olive);
    expect(orderedCards(room.room.document)).toHaveLength(1);
    expect(await reopened(bob)).toEqual({ boxes: ['Box text', 'Box new text'], authors: ['Cy'] });

    // Bob's format and paragraph change in the source are nested: the engine would decide them
    // with the move, and no card holds both. In the copy they join the move's card
    await formatInBox(bob, 0);
    expect(refusalsOf(bob)).toEqual(['ordered-refused/nested', 'ordered-refused/nested']);
    await formatInBox(bob, 1);
    converged(room, bob, cy, olive);
    expect(orderedCards(room.room.document)).toHaveLength(1);
    expect(await reopened(cy)).toEqual({
      boxes: ['Box text', 'Box new text'],
      authors: ['Bob', 'Cy'],
    });

    // The move's reject takes the copy with Cy's words and Bob's records on every copy
    await decide(room, olive, 'Cy', 'rejected');
    converged(room, bob, cy, olive);
    expect(await reopened(olive)).toEqual({ boxes: ['Box text'], authors: [] });
  });
});
