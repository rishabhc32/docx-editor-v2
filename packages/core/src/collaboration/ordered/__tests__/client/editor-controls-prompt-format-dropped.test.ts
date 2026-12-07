// A pending format on a control's prompt, once content takes the prompt's place, with real
// editors and one ordered room (task 9.6). Word drops the prompt's runs with any revision on them
// (`~$p4-enter-tracked.docx`), so the prompt the engine keeps for a control that names no
// glossary block holds no format record either: a reject of the content shows the prompt as it was
// before the format, an accept leaves nothing pending, and only an undo or a take-back gives the
// format back. The room once kept the record on the hidden prompt, so Reject All showed the prompt
// again with one card left, and Accept All left a pending record in the glossary that no card
// showed. A block prompt of two paragraphs, and a glossary block of two paragraphs that a control
// names, show the same way: the room once left them, so a reject showed the prompt with the
// format again. Each step is compared with the editor alone, and with the file saved and reopened.

import { afterEach, describe, expect, test } from 'bun:test';
import { strFromU8, unzipSync } from 'fflate';
import { createDocxEditor } from '../../../../editor/docx-editor.ts';
import { openOrderedWordFile } from '../../client/open.ts';
import { orderedCards } from '../../decide.ts';
import { suggestionsOnlyPolicy } from '../../room/suggestions-only.ts';
import { checkEveryCard, checkFold, mediaStore } from '../fold-check.ts';
import { docx, p, t, W } from '../word-fixtures.ts';
import {
  caretAt,
  closeAll,
  editorXml,
  join,
  localRoom,
  ORGANISER,
  sameAsRoom,
  screenFollowsList,
  settle,
  surface,
  type Person,
} from './editor-harness.ts';
import { reviewTestModule } from './review-module.ts';

afterEach(closeAll);

const FACE = '<w:rStyle w:val="PlaceholderText"/>';
/** Bob's pending bold on the prompt's words " here to ". */
const BOBS =
  `${FACE}<w:b/><w:rPrChange w:id="7" w:author="Bob" w:date="2026-10-28T08:00:00Z">` +
  `<w:rPr>${FACE}</w:rPr></w:rPrChange>`;
const sdt = (props: string, content: string) =>
  `<w:sdt><w:sdtPr>${props}</w:sdtPr><w:sdtContent>${content}</w:sdtContent></w:sdt>`;
const promptRuns = (bob: boolean) =>
  t('Click or tap', FACE) + t(' here to ', bob ? BOBS : FACE) + t('enter text.', FACE);
/** A glossary block of two paragraphs, named `Terms`. */
const GLOSSARY = {
  parts: {
    'word/glossary/document.xml':
      `<w:glossaryDocument xmlns:w="${W}"><w:docParts><w:docPart><w:docPartPr>` +
      '<w:name w:val="Terms"/><w:category><w:name w:val="General"/>' +
      '<w:gallery w:val="placeholder"/></w:category></w:docPartPr><w:docPartBody>' +
      `${p(t('Terms apply.', FACE))}${p(t('Courts decide.', FACE))}</w:docPartBody></w:docPart>` +
      '</w:docParts></w:glossaryDocument>',
  },
  contentTypes:
    '<Override PartName="/word/glossary/document.xml" ContentType="application/' +
    'vnd.openxmlformats-officedocument.wordprocessingml.document.glossary+xml"/>',
  relationships:
    '<Relationship Id="rIdGlossary" Type="http://schemas.openxmlformats.org/officeDocument/' +
    '2006/relationships/glossaryDocument" Target="glossary/document.xml"/>',
};
const TERMS = '<w:placeholder><w:docPart w:val="Terms"/></w:placeholder><w:showingPlcHdr/>';
const blockOf = (props: string, prompt: string, extras = {}) =>
  docx(p(t('Name:')) + sdt(props, prompt) + p(t('Signed.')), extras);
const TERM = p(t('and the term', FACE));

/**
 * Each shape: its file, the prompt's line, where it starts, and the line of the words a format
 * takes (Bob's words).
 */
const SHAPES = [
  {
    name: 'inline',
    file: (bob: boolean) =>
      docx(
        p(t('Name: ') + sdt('<w:showingPlcHdr/><w:text/>', promptRuns(bob)) + t(' end.')) +
          p(t('Signed.'))
      ),
    line: 0,
    start: 6,
    words: 0,
  },
  {
    name: 'block',
    file: (bob: boolean) => blockOf('<w:showingPlcHdr/>', p(promptRuns(bob))),
    line: 1,
    start: 0,
    words: 1,
  },
  {
    name: 'block of two paragraphs, the format in the first',
    file: (bob: boolean) => blockOf('<w:showingPlcHdr/>', p(promptRuns(bob)) + TERM),
    line: 1,
    start: 0,
    words: 1,
  },
  {
    name: 'block of two paragraphs, the format in the second',
    file: (bob: boolean) => blockOf('<w:showingPlcHdr/>', TERM + p(promptRuns(bob))),
    line: 1,
    start: 0,
    words: 2,
  },
  {
    name: 'block that names a glossary block of two paragraphs',
    file: (bob: boolean) => blockOf(TERMS, p(promptRuns(bob)), GLOSSARY),
    line: 1,
    start: 0,
    words: 1,
  },
  {
    name: 'block of two paragraphs that names a glossary block of two paragraphs',
    file: (bob: boolean) => blockOf(TERMS, p(promptRuns(bob)) + TERM, GLOSSARY),
    line: 1,
    start: 0,
    words: 1,
  },
] as const;
type Shape = (typeof SHAPES)[number];

/** A step: a format on the prompt's words, typing over the prompt, a decision, a deletion, undo. */
type Step =
  | 'format'
  | 'suggest'
  | 'type'
  | 'accept'
  | 'reject'
  | 'accept all'
  | 'reject all'
  | 'empty'
  | 'undo'
  | 'redo';

/** The revision cards a person sees, by author. */
const cards = (person: Person) =>
  person.editor
    .getReviewItems()
    .flatMap((item) => (item.kind === 'revision' && 'author' in item ? [item.author] : []))
    .sort();

/** The organiser decides the card of her own typing. */
function decide(person: Person, action: 'accept' | 'reject', typist: string): void {
  const card = person.editor
    .getReviewItems()
    .find((item) => item.kind === 'revision' && 'author' in item && item.author === typist);
  if (card === undefined) throw new Error(`no card of ${typist}'s`);
  const result =
    action === 'accept'
      ? person.editor.acceptReviewItem(card.key)
      : person.editor.rejectReviewItem(card.key);
  expect(result.ok).toBe(true);
}

function step(person: Person, what: Step, shape: Shape, typist: string): void {
  const { line, start, words } = shape;
  if (what === 'format' || what === 'suggest') person.editor.setMode('suggesting');
  if (what === 'type' || what === 'empty') person.editor.setMode('edit');
  if (what === 'format') {
    caretAt(person, words, start + 12, start + 16);
    surface(person).setRunProperty('b', {});
  } else if (what === 'suggest' || what === 'type') {
    caretAt(person, line, start + 3);
    surface(person).insertPlainText('Q');
  } else if (what === 'accept' || what === 'reject') {
    decide(person, what, typist);
  } else if (what === 'accept all' || what === 'reject all') {
    const action = what === 'accept all' ? 'accept' : 'reject';
    const command = { type: 'resolveAllReviewChanges', action, scope: 'document' };
    expect(person.editor.exec(command as never).ok).toBe(true);
  } else if (what === 'empty') {
    caretAt(person, line, start, start + 1);
    surface(person).deleteBackward();
  } else if (what === 'undo') {
    surface(person).undo();
  } else {
    surface(person).redo();
  }
}

/** The control without ids, dates and paragraph ids, which the room and the editor mint apart. */
const stable = (xml: string): string =>
  (/<w:sdt>.*<\/w:sdt>/s.exec(xml)?.[0] ?? '<none>')
    .replace(/ w14:(paraId|textId)="[^"]*"/g, '')
    .replace(/ w:(id|date)="[^"]*"/g, '');

interface Seen {
  readonly control: string;
  readonly cards: string[];
}

/** What each step shows on the editor alone, where one person takes every step. */
function aloneSteps(
  file: Uint8Array,
  steps: readonly Step[],
  shape: Shape,
  author: string
): Seen[] {
  const container = document.createElement('div');
  document.body.append(container);
  const editor = createDocxEditor({
    container,
    document: file,
    author,
    mode: 'edit',
    modules: [reviewTestModule()],
  });
  try {
    const person = { name: 'alone', editor, container, refusals: [] } as unknown as Person;
    return steps.map((what) => {
      step(person, what, shape, author);
      return { control: stable(editorXml(person)), cards: cards(person) };
    });
  } finally {
    editor.destroy();
    container.remove();
  }
}

function converged(room: ReturnType<typeof localRoom>, ...people: Person[]): void {
  for (const person of people) {
    expect({ person: person.name, refusals: person.refusals }).toEqual({
      person: person.name,
      refusals: [],
    });
    expect({ person: person.name, room: sameAsRoom(person, room) }).toEqual({
      person: person.name,
      room: true,
    });
    expect({ person: person.name, screen: screenFollowsList(person) }).toEqual({
      person: person.name,
      screen: true,
    });
  }
}

/** The pending format records the person's saved file holds, and the cards it opens with. */
async function saved(person: Person): Promise<{ records: number; cards: readonly string[] }> {
  const bytes = new Uint8Array(await person.editor.save());
  const parts = unzipSync(bytes);
  const records = Object.entries(parts)
    .filter(([name]) => name.endsWith('.xml'))
    .reduce((n, [, data]) => n + (strFromU8(data).match(/<w:rPrChange /g)?.length ?? 0), 0);
  const again = openOrderedWordFile(bytes, { file: 2 }).document;
  return {
    records,
    cards: orderedCards(again)
      .map((card) => card.author)
      .sort(),
  };
}

/** The organiser's steps over Bob's pending format, and what the last one leaves in the file. */
const SEQUENCES: readonly (readonly [readonly Step[], number])[] = [
  [['suggest', 'reject'], 0],
  [['suggest', 'accept'], 0],
  [['suggest', 'reject all'], 0],
  [['suggest', 'accept all'], 0],
  [['suggest', 'undo', 'redo', 'reject'], 0],
  [['suggest', 'accept', 'empty', 'undo'], 0],
  [['type', 'empty', 'undo', 'undo'], 1],
  [['type', 'undo'], 1],
];

describe("the organiser's typing over a prompt that holds Bob's pending format", () => {
  for (const shape of SHAPES)
    for (const [steps, records] of SEQUENCES)
      test(`${shape.name}: ${steps.join(', ')}, as the editor alone`, async () => {
        const file = shape.file(true);
        const expected = aloneSteps(file, steps, shape, 'Olga');
        const review = reviewTestModule();
        const room = localRoom(file, { policy: suggestionsOnlyPolicy() });
        const olga = await join(room, 'Olga', {
          mode: 'edit',
          login: ORGANISER,
          wordFile: file,
          review,
        });
        const cy = await join(room, 'Cy', { wordFile: file, review });
        const shown: Seen[] = [];
        for (const what of steps) {
          step(olga, what, shape, 'Olga');
          await settle();
          converged(room, olga, cy);
          expect(stable(editorXml(olga))).toBe(stable(editorXml(cy)));
          shown.push({ control: stable(editorXml(cy)), cards: cards(cy) });
        }

        expect(shown).toEqual(expected);
        expect(await saved(cy)).toEqual({ records, cards: expected.at(-1)?.cards ?? [] });
        const { base } = openOrderedWordFile(file, { file: 1 });
        await checkFold(room.room.document, base, mediaStore(base), steps.join());
        await checkEveryCard(room.room.document, base, mediaStore(base), steps.join());
      });
});

/**
 * A party's own format on the prompt, then the same party's typing over it (a random room
 * session): the organiser's Accept All or Reject All, or the party's undo of the typing.
 */
const OWN: readonly (readonly [Step, number])[] = [
  ['reject all', 0],
  ['accept all', 0],
  ['undo', 1],
];

describe("a party's typing over the party's own pending format on the prompt", () => {
  for (const shape of SHAPES)
    for (const [last, records] of OWN)
      test(`${shape.name}: then ${last}, as the editor alone`, async () => {
        const file = shape.file(false);
        const expected = aloneSteps(file, ['format', 'suggest', last], shape, 'Cy').at(-1);
        const review = reviewTestModule();
        const room = localRoom(file, { policy: suggestionsOnlyPolicy() });
        const olga = await join(room, 'Olga', {
          mode: 'edit',
          login: ORGANISER,
          wordFile: file,
          review,
        });
        const cy = await join(room, 'Cy', { wordFile: file, review });
        step(cy, 'format', shape, 'Cy');
        await settle();
        step(cy, 'suggest', shape, 'Cy');
        await settle();
        converged(room, olga, cy);
        expect(cards(olga)).toEqual(['Cy']);
        const { base } = openOrderedWordFile(file, { file: 1 });
        await checkFold(room.room.document, base, mediaStore(base), 'filled');
        expect(await checkEveryCard(room.room.document, base, mediaStore(base), 'filled')).toBe(1);
        step(last === 'undo' ? cy : olga, last, shape, 'Cy');
        await settle();
        converged(room, olga, cy);
        const seen = { control: stable(editorXml(olga)), cards: cards(olga) };
        expect(seen).toEqual(expected!);
        expect({ control: stable(editorXml(cy)), cards: cards(cy) }).toEqual(seen);
        expect(await saved(olga)).toEqual({ records, cards: seen.cards });
      });
});
