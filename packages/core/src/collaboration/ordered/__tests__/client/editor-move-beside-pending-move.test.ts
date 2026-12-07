// A move of words that end where another person's pending move begins, with real editors and
// one room: the room takes it (the other move's range marker holds no content), every copy ends
// as the room, a save opens to both moves, and each reject gives the file back on every copy.

import { afterEach, describe, expect, test } from 'bun:test';
import { openOrderedWordFile } from '../../client/open.ts';
import { orderedViewParagraph } from '../../compose/compose.ts';
import { orderedCards } from '../../decide.ts';
import { orderedPlaceAt } from '../../edits/places.ts';
import { encodeOrderedClientMessage } from '../../protocol/codec.ts';
import { suggestionsOnlyPolicy } from '../../room/suggestions-only.ts';
import { testPerson } from '../test-persons.ts';
import { docx, p, t } from '../word-fixtures.ts';
import {
  BODY,
  closeAll,
  CODE,
  editorXml,
  join,
  listXml,
  localRoom,
  ORGANISER,
  PARTY,
  ROOM,
  sameAsRoom,
  settle,
  type Person,
} from './editor-harness.ts';
import type { OrderedLocalRoom } from '../../client/local-room.ts';

afterEach(closeAll);

const FILE = docx(p(t('Cloud and serverless.')) + p(t('Read online.')));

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

/** The text a saved file opens to, and its pending suggestions' authors. */
async function reopened(person: Person): Promise<{ text: string[]; authors: string[] }> {
  const doc = openOrderedWordFile(new Uint8Array(await person.editor.save()), { file: 2 }).document;
  const text = [0, 1].map(
    (index) =>
      orderedViewParagraph(doc, BODY, index)
        ?.chars.filter((c) => !c.deleted)
        .map((c) => c.ch)
        .join('') ?? ''
  );
  const authors = [...doc.suggestions.values()]
    .filter((s) => s.status === 'pending')
    .map((s) => s.attribution.author);
  return { text, authors: authors.sort() };
}

describe("a move of words that end where another person's pending move begins", () => {
  test('goes in, and every copy decides both moves alike', async () => {
    const room = localRoom(FILE, { policy: suggestionsOnlyPolicy() });
    const ana = await join(room, 'Ana', { wordFile: FILE });
    const olive = await join(room, 'Olive', { wordFile: FILE, mode: 'edit', login: ORGANISER });

    // Cara's and Dan's pages send moves, as the room's wire has them (no editor gesture makes one)
    const host = async (name: string) => {
      const peer = room.transport({ person: testPerson(name), ...PARTY }).connect({
        open: () => {},
        close: () => {},
        message: () => {},
      });
      const hello = { v: 3, type: 'hello', room: ROOM, file: 1, last: 0, code: CODE } as const;
      peer.send(encodeOrderedClientMessage({ ...hello, namespace: `${name.toLowerCase()}-1` }));
      await settle(4);
      return peer;
    };
    const at = (index: number, offset: number) => {
      const view = orderedViewParagraph(room.room.document, BODY, index);
      if (!view) {
        throw new Error(`no paragraph ${index}`);
      }

      return orderedPlaceAt(view, offset);
    };
    const move = { v: 1, kind: 'move', part: BODY, mode: 'suggest' } as const;

    // Cara moves "Cloud " to the end of "Read online."; Dan moves "online.", which ends where
    // Cara's destination range begins, to the end of the first paragraph
    const cara = await host('Cara');
    const caraMove = { ...move, id: 'cara-1:1', from: at(0, 0), to: at(0, 6), place: at(1, 12) };
    cara.send(encodeOrderedClientMessage({ v: 3, type: 'changes', changes: [caraMove] }));
    await settle();
    const order = room.room.order;
    const dan = await host('Dan');
    const danMove = { ...move, id: 'dan-1:1', from: at(1, 5), to: at(1, 12), place: at(0, 21) };
    dan.send(encodeOrderedClientMessage({ v: 3, type: 'changes', changes: [danMove] }));
    await settle();
    expect(room.room.order).toBe(order + 1);
    converged(room, ana, olive);
    for (const person of [ana, olive]) {
      expect(await reopened(person)).toEqual({
        text: ['and serverless.online.', 'Read Cloud '],
        authors: ['Cara', 'Dan'],
      });
    }

    // Each reject gives that move back on every copy
    for (const author of ['Dan', 'Cara']) {
      const doc = room.room.document;
      const card = orderedCards(doc).find((c) =>
        c.suggestions.some((id) => doc.suggestions.get(id)?.attribution.author === author)
      );
      if (!card) {
        throw new Error(`no card of ${author}`);
      }

      olive.handle.session.requestDecision(card.id, 'rejected');
      await settle();
      converged(room, ana, olive);
    }

    expect(await reopened(ana)).toEqual({
      text: ['Cloud and serverless.', 'Read online.'],
      authors: [],
    });
  });
});
