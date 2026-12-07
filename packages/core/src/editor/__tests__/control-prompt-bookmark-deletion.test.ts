// A bookmark or a file's pending deletion or insertion inside a content control's prompt, when a
// value or typed words replace the prompt, directly and as a suggestion.
//
// Typed words take the prompt's place inside the bookmark, as a value does: the emptied prompt
// is no point bookmark for them to follow, so the bookmark's end stayed in the control and did
// not go before it. A reject keeps each marker of the bookmark. The words a pending deletion
// strikes in the prompt are the prompt's: content replaces them with the prompt, and the
// glossary keeps them with it, so a reject shows the deletion again, also after a reopen, when the
// prompt comes from the glossary and the deletion is a review item again. Kept beside the value, they
// showed struck prompt words beside it, a typed character landed inside the deletion, and a
// suggestion over them was refused.

import { GlobalRegistrator } from '@happy-dom/global-registrator';
if (!GlobalRegistrator.isRegistered) GlobalRegistrator.register();

import { afterEach, describe, expect, test } from 'bun:test';
import { strToU8, zipSync } from 'fflate';
import {
  collectReviewItems as engineCollectReviewItems,
  findNode,
  revisionItemsOf,
  serializeOoxmlPart,
} from '@docx-editor.dev/core/store';
import type { EditorModule } from '../../contracts/modules.ts';
import { createDocxEditor, type DocxEditorInstance } from '../docx-editor.ts';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const CT = 'http://schemas.openxmlformats.org/package/2006/content-types';
const REL = 'http://schemas.openxmlformats.org/package/2006/relationships';
const OD = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const WML = 'application/vnd.openxmlformats-officedocument.wordprocessingml';

const FACE = '<w:rPr><w:rStyle w:val="PlaceholderText"/></w:rPr>';
const run = (text: string) => `<w:r>${FACE}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const START = '<w:bookmarkStart w:id="7" w:name="mark"/>';
const END = '<w:bookmarkEnd w:id="7"/>';
const ADDED =
  '<w:ins w:id="32" w:author="Cara" w:date="2026-01-01T00:00:00Z">' + run('or ') + '</w:ins>';
const STRUCK =
  '<w:del w:id="31" w:author="Cara" w:date="2026-01-01T00:00:00Z">' +
  `<w:r>${FACE}<w:delText xml:space="preserve">or </w:delText></w:r></w:del>`;

/**
 * "Prompt: " and an inline control showing `prompt`; `before` goes before "Prompt: ", and `next`
 * is a paragraph after it.
 */
function docx(prompt: string, before = '', next?: string): Uint8Array {
  const body =
    `<w:p>${before}<w:r><w:t xml:space="preserve">Prompt: </w:t></w:r><w:sdt><w:sdtPr><w:showingPlcHdr/>` +
    `</w:sdtPr><w:sdtContent>${prompt}</w:sdtContent></w:sdt><w:r><w:t xml:space="preserve"> After.</w:t></w:r></w:p>` +
    (next === undefined ? '' : `<w:p>${next}</w:p>`);
  return zipSync({
    '[Content_Types].xml': strToU8(
      `<Types xmlns="${CT}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` +
        `<Override PartName="/word/document.xml" ContentType="${WML}.document.main+xml"/></Types>`
    ),
    '_rels/.rels': strToU8(
      `<Relationships xmlns="${REL}"><Relationship Id="rId1" Type="${OD}/officeDocument" Target="word/document.xml"/></Relationships>`
    ),
    'word/document.xml': strToU8(
      `<w:document xmlns:w="${W}"><w:body>${body}</w:body></w:document>`
    ),
  });
}

/** The engine's own review derivation, wired as a module (core may not import pro). */
function reviewModule(): EditorModule {
  return {
    id: 'review',
    review: {
      displayModes: ['all-markup', 'proposed', 'original'],
      collectReviewItems: engineCollectReviewItems,
      revisionItemsOfParagraph: (part, paragraphId) => {
        const paragraph = findNode(part, paragraphId);
        if (!paragraph || paragraph.kind !== 'paragraph') return [];
        return revisionItemsOf({ ...part, root: paragraph });
      },
    },
  };
}

const editors: DocxEditorInstance[] = [];
const containers: HTMLElement[] = [];
afterEach(() => {
  for (const editor of editors.splice(0)) editor.destroy();
  for (const container of containers.splice(0)) container.remove();
});

function open(bytes: Uint8Array): DocxEditorInstance {
  const container = document.createElement('div');
  document.body.append(container);
  containers.push(container);
  const editor = createDocxEditor({
    container,
    document: bytes,
    author: 'Olga',
    modules: [reviewModule()],
  });
  if (!editor.surface) throw new Error('surface failed to mount');
  editors.push(editor);
  return editor;
}

/** The paragraph's words and marks in order; a struck word is `-word`, an inserted one `+word`. */
function sketch(editor: DocxEditorInstance): string[] {
  const xml = serializeOoxmlPart(editor.surface!.session.part());
  const found = xml.matchAll(
    /<w:(ins|del) [^>]*>|<\/w:(ins|del)>|<w:t(?: [^>]*)?>([^<]*)<\/w:t>|<w:delText(?: [^>]*)?>([^<]*)<|<w:(bookmarkStart|bookmarkEnd) /g
  );
  let wrapper = '';
  const out: string[] = [];
  for (const [, open, close, text, struck, marker] of found) {
    if (open !== undefined) wrapper = open;
    else if (close !== undefined) wrapper = '';
    else if (marker !== undefined) out.push(marker);
    else if (struck !== undefined) out.push(`-${struck}`);
    else out.push(`${wrapper === 'ins' ? '+' : wrapper === 'del' ? '!' : ''}${text}`);
  }
  return out;
}

const FILLS = {
  value: (editor: DocxEditorInstance) => {
    const surface = editor.surface!;
    const id = surface.layout().contentControls?.[0]?.id;
    expect(surface.contentControls.setValue(id!, 'Jo')).toBe(true);
  },
  typing: (editor: DocxEditorInstance) => {
    const surface = editor.surface!;
    const paragraphId = surface.session.paragraphIds()[0]!;
    surface.setSelection({
      anchor: { paragraphId, offset: 8 },
      head: { paragraphId, offset: 8 + 'Click or tap here to enter text.'.length },
    });
    for (const character of 'Jo') surface.type(character);
    expect(surface.state().lastRejection).toBeNull();
  },
} as const;

/** The authors of the editor's pending revisions. */
const revisionAuthors = (editor: DocxEditorInstance) =>
  editor.getReviewItems().flatMap((item) => (item.kind === 'revision' ? [item.author] : []));

async function decided(editor: DocxEditorInstance, accept: boolean): Promise<DocxEditorInstance> {
  for (const item of editor.getReviewItems()) {
    if (item.kind === 'revision' && item.author === 'Olga') {
      const decision = accept
        ? editor.acceptReviewItem(item.key)
        : editor.rejectReviewItem(item.key);
      expect(decision.ok).toBe(true);
    }
  }

  return open(new Uint8Array(await editor.save()));
}

describe('a bookmark inside a prompt that a value or typed words replace', () => {
  const SHAPES = [
    {
      name: 'the whole bookmark',
      file: docx(run('Click ') + START + run('or tap her') + END + run('e to enter text.')),
      prompt: [
        'Prompt: ',
        'bookmarkStart',
        'Click ',
        'or tap her',
        'e to enter text.',
        'bookmarkEnd',
      ],
    },
    {
      name: "the bookmark's end",
      file: docx(run('Click ') + run('or tap her') + END + run('e to enter text.'), START),
      prompt: [
        'bookmarkStart',
        'Prompt: ',
        'Click ',
        'or tap her',
        'e to enter text.',
        'bookmarkEnd',
      ],
    },
  ];

  for (const shape of SHAPES) {
    for (const [how, fill] of Object.entries(FILLS)) {
      test(`${shape.name}, ${how}: the bookmark keeps the first word, and a reject keeps it`, async () => {
        const direct = open(shape.file);
        fill(direct);
        const words = sketch(direct).filter((entry) => entry !== 'Prompt: ' && entry !== ' After.');
        expect(words.slice(words.indexOf('bookmarkStart'))).toEqual(
          how === 'value'
            ? ['bookmarkStart', 'Jo', 'bookmarkEnd']
            : ['bookmarkStart', 'J', 'bookmarkEnd', 'o']
        );

        const suggested = open(shape.file);
        expect(suggested.setEditingMode('suggesting').ok).toBe(true);
        fill(suggested);
        expect(sketch(await decided(suggested, false))).toEqual([...shape.prompt, ' After.']);
      });
    }
  }
});

describe('a paste over a prompt that holds a bookmark', () => {
  // The paste takes the prompt's place inside the bookmark, as a value and typed words do, and a
  // tracked paste keeps the bookmark's markers outside its insertion. Before, the paste went
  // after the bookmark's end, and a tracked paste took that end into its insertion.
  const SHAPES = [
    {
      name: 'the whole bookmark',
      file: docx(run('Click ') + START + run('or tap her') + END + run('e to enter text.')),
      pasted: ['Prompt: ', 'bookmarkStart', '+Jo', 'bookmarkEnd', ' After.'],
      prompt: [
        'Prompt: ',
        'bookmarkStart',
        'Click ',
        'or tap her',
        'e to enter text.',
        'bookmarkEnd',
        ' After.',
      ],
    },
    {
      name: "the bookmark's end",
      file: docx(run('Click ') + run('or tap her') + END + run('e to enter text.'), START),
      pasted: ['bookmarkStart', 'Prompt: ', '+Jo', 'bookmarkEnd', ' After.'],
      prompt: [
        'bookmarkStart',
        'Prompt: ',
        'Click ',
        'or tap her',
        'e to enter text.',
        'bookmarkEnd',
        ' After.',
      ],
    },
  ];

  for (const shape of SHAPES) {
    test(`${shape.name}: a suggested paste is inside it, decided both ways, after a reopen too`, async () => {
      for (const reopen of [false, true]) {
        for (const accept of [false, true]) {
          let editor = open(shape.file);
          expect(editor.setEditingMode('suggesting').ok).toBe(true);
          const surface = editor.surface!;
          const paragraphId = surface.session.paragraphIds()[0]!;
          surface.setSelection({
            anchor: { paragraphId, offset: 10 },
            head: { paragraphId, offset: 10 },
          });
          expect(surface.pasteRich('Jo', '<p>Jo</p>')).toBe(true);
          expect(sketch(editor)).toEqual(shape.pasted);
          expect(serializeOoxmlPart(surface.session.part())).not.toMatch(
            /<w:bookmarkEnd [^>]*\/><\/w:ins>/
          );
          if (reopen) {
            editor = open(new Uint8Array(await editor.save()));
          }

          const words = sketch(await decided(editor, accept));
          expect({ reopen, accept, words }).toEqual({
            reopen,
            accept,
            words: accept ? shape.pasted.map((word) => word.replace(/^\+/, '')) : shape.prompt,
          });
        }
      }
    });
  }
});

describe("a file's pending deletion or insertion inside a prompt that a value or typed words replace", () => {
  const SHAPES = [
    {
      name: 'deletion',
      file: docx(run('Click ') + STRUCK + run('tap her') + run('e to enter text.')),
      prompt: ['Prompt: ', 'Click ', '-or ', 'tap her', 'e to enter text.', ' After.'],
    },
    {
      name: 'insertion',
      file: docx(run('Click ') + ADDED + run('tap her') + run('e to enter text.')),
      prompt: ['Prompt: ', 'Click ', '+or ', 'tap her', 'e to enter text.', ' After.'],
    },
  ];

  for (const shape of SHAPES) {
    for (const [how, fill] of Object.entries(FILLS)) {
      test(`${shape.name}, ${how}: the marked words go with the prompt, and a reject shows them again`, async () => {
        const direct = open(shape.file);
        fill(direct);
        expect(sketch(direct)).toEqual(['Prompt: ', 'Jo', ' After.']);
        expect(sketch(open(new Uint8Array(await direct.save())))).toEqual([
          'Prompt: ',
          'Jo',
          ' After.',
        ]);

        for (const reopen of [false, true]) {
          for (const accept of [false, true]) {
            let suggested = open(shape.file);
            expect(suggested.setEditingMode('suggesting').ok).toBe(true);
            fill(suggested);
            expect(sketch(suggested)).toEqual(['Prompt: ', '+Jo', ' After.']);
            if (reopen) {
              suggested = open(new Uint8Array(await suggested.save()));
            }

            expect(revisionAuthors(suggested)).toEqual(['Olga']);
            const after = await decided(suggested, accept);
            expect({
              reopen,
              accept,
              words: sketch(after),
              authors: revisionAuthors(after),
            }).toEqual({
              reopen,
              accept,
              words: accept ? ['Prompt: ', 'Jo', ' After.'] : shape.prompt,
              authors: accept ? [] : ['Cara'],
            });
          }
        }
      });
    }
  }
});

describe("content over a prompt that holds one half of the file's pending move", () => {
  // The glossary that keeps a replaced prompt is a document of its own (ECMA-376 Part 1, 17.12),
  // and a move's halves pair by their range's name in one document (17.13.5.21 to 17.13.5.24):
  // the prompt cannot take that half with it, so a value or typed words are refused, directly and
  // as a suggestion, until the move is decided. Before, a value kept the moved words beside it,
  // typing landed inside them, and a suggestion was refused.
  const BY = 'w:author="Cara" w:date="2026-01-01T00:00:00Z"';
  const half = (kind: 'moveFrom' | 'moveTo', words: string) =>
    `<w:${kind}RangeStart w:id="${kind === 'moveFrom' ? 40 : 42}" ${BY} w:name="move1"/>` +
    `<w:${kind} w:id="${kind === 'moveFrom' ? 41 : 43}" ${BY}>${words}</w:${kind}>` +
    `<w:${kind}RangeEnd w:id="${kind === 'moveFrom' ? 40 : 42}"/>`;
  const plain = '<w:r><w:t xml:space="preserve">or </w:t></w:r>';
  const SHAPES = [
    {
      name: 'the source',
      file: docx(
        run('Click ') + half('moveFrom', run('or ')) + run('tap her'),
        '',
        half('moveTo', plain)
      ),
    },
    {
      name: 'the destination',
      file: docx(
        run('Click ') + half('moveTo', run('or ')) + run('tap her'),
        '',
        half('moveFrom', plain)
      ),
    },
  ];

  for (const shape of SHAPES) {
    test(`${shape.name} in the prompt: each fill is refused until the move is decided`, async () => {
      for (const mode of ['editing', 'suggesting'] as const) {
        const editor = open(shape.file);
        expect(editor.setEditingMode(mode).ok).toBe(true);
        const surface = editor.surface!;
        const before = sketch(editor);
        const id = surface.layout().contentControls?.[0]?.id;
        expect([mode, surface.contentControls.setValue(id!, 'Jo')]).toEqual([mode, false]);
        const paragraphId = surface.session.paragraphIds()[0]!;
        surface.setSelection({
          anchor: { paragraphId, offset: 8 },
          head: { paragraphId, offset: 8 + 'Click or tap her'.length },
        });
        surface.type('J');
        expect([mode, surface.state().lastRejection]).toEqual([mode, 'unsupported']);
        expect(sketch(editor)).toEqual(before);
      }

      for (const accept of [true, false]) {
        const editor = open(shape.file);
        const [move] = editor.getReviewItems().filter((item) => item.kind === 'revision');
        expect(move).toBeDefined();
        const decision = accept
          ? editor.acceptReviewItem(move!.key)
          : editor.rejectReviewItem(move!.key);
        expect(decision.ok).toBe(true);
        const id = editor.surface!.layout().contentControls?.[0]?.id;
        expect(editor.surface!.contentControls.setValue(id!, 'Jo')).toBe(true);
        expect(sketch(open(new Uint8Array(await editor.save())))).toContain('Jo');
      }
    });
  }
});
