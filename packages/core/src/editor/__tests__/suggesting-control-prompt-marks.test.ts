// A comment's markers or a bookmark inside a content control's prompt, when a suggestion replaces
// the prompt. The value keeps them in the body beside it (`valueContent`), and the glossary block
// that keeps the prompt held a copy of them too: a reject showed that copy again, so the body had
// the comment's end and reference, or the bookmark, twice. The block now keeps the prompt without
// the marks the body keeps, so each mark stays once, live and after a save and reopen.
//
// A block an earlier build wrote still holds such marks. A prompt shown again from it takes only
// a comment's marker that the body lacks, of a comment the file holds, as the room shows it: any
// other mark names an item of the glossary's own document, or one the body holds already.

import { GlobalRegistrator } from '@happy-dom/global-registrator';
if (!GlobalRegistrator.isRegistered) GlobalRegistrator.register();

import { afterEach, describe, expect, test } from 'bun:test';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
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
const run = (text: string, face = '') =>
  `<w:r>${face}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const START = '<w:commentRangeStart w:id="0"/>';
const END = '<w:commentRangeEnd w:id="0"/>';
const REFERENCE = '<w:r><w:commentReference w:id="0"/></w:r>';
const BOOKMARK_START = '<w:bookmarkStart w:id="7" w:name="party"/>';
const BOOKMARK_END = '<w:bookmarkEnd w:id="7"/>';
const control = (properties: string, content: string) =>
  `<w:sdt><w:sdtPr>${properties}<w:showingPlcHdr/></w:sdtPr><w:sdtContent>${content}</w:sdtContent></w:sdt>`;
/** Word's prompt with `inside` between "Click or tap her" and "e to enter text.". */
const prompt = (inside: string, before = '') =>
  `${run('Click ', FACE)}${before}${run('or tap her', FACE)}${inside}${run('e to enter text.', FACE)}`;

interface Case {
  readonly name: string;
  readonly body: string;
  /** Where the prompt's words start: its paragraph and offset. */
  readonly at: readonly [number, number];
  /** The marks, each of which the body must hold once. */
  readonly marks: readonly string[];
}

const CASES: readonly Case[] = [
  {
    name: "a comment's end inside an inline prompt",
    body: `<w:p>${START}${run('Prompt: ')}${control('<w:text/>', prompt(END + REFERENCE))}</w:p>`,
    at: [0, 8],
    marks: [START, END, REFERENCE],
  },
  {
    name: 'a whole comment inside an inline prompt',
    body: `<w:p>${run('Prompt: ')}${control('<w:text/>', prompt(END + REFERENCE, START))}</w:p>`,
    at: [0, 8],
    marks: [START, END, REFERENCE],
  },
  {
    name: "a comment's end inside a block prompt",
    body:
      `<w:p>${START}${run('Before.')}</w:p>` +
      `${control('', `<w:p>${prompt(END + REFERENCE)}</w:p>`)}<w:p>${run('After.')}</w:p>`,
    at: [1, 0],
    marks: [START, END, REFERENCE],
  },
  {
    name: 'a bookmark inside an inline prompt',
    body: `<w:p>${run('Prompt: ')}${control('<w:text/>', prompt(BOOKMARK_END, BOOKMARK_START))}</w:p>`,
    at: [0, 8],
    marks: [BOOKMARK_START, BOOKMARK_END],
  },
];

function docx(body: string, glossary?: string): Uint8Array {
  const GLOSSARY = `${OD}/glossaryDocument`;
  return zipSync({
    '[Content_Types].xml': strToU8(
      `<Types xmlns="${CT}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` +
        `<Override PartName="/word/document.xml" ContentType="${WML}.document.main+xml"/>` +
        `<Override PartName="/word/glossary/document.xml" ContentType="${WML}.document.glossary+xml"/>` +
        `<Override PartName="/word/comments.xml" ContentType="${WML}.comments+xml"/></Types>`
    ),
    '_rels/.rels': strToU8(
      `<Relationships xmlns="${REL}"><Relationship Id="rId1" Type="${OD}/officeDocument" Target="word/document.xml"/></Relationships>`
    ),
    'word/_rels/document.xml.rels': strToU8(
      `<Relationships xmlns="${REL}"><Relationship Id="rId2" Type="${OD}/comments" Target="comments.xml"/>` +
        `${glossary === undefined ? '' : `<Relationship Id="rId3" Type="${GLOSSARY}" Target="glossary/document.xml"/>`}</Relationships>`
    ),
    'word/comments.xml': strToU8(
      `<w:comments xmlns:w="${W}"><w:comment w:id="0" w:author="Cara" w:date="2026-01-01T00:00:00Z" w:initials="C">` +
        `<w:p>${run('Check this.')}</w:p></w:comment></w:comments>`
    ),
    'word/document.xml': strToU8(
      `<w:document xmlns:w="${W}"><w:body>${body}</w:body></w:document>`
    ),
    ...(glossary === undefined
      ? {}
      : {
          'word/glossary/document.xml': strToU8(
            `<w:glossaryDocument xmlns:w="${W}"><w:docParts><w:docPart><w:docPartPr><w:name w:val="Prompt1"/>` +
              '<w:category><w:name w:val="General"/><w:gallery w:val="placeholder"/></w:category>' +
              `</w:docPartPr><w:docPartBody><w:p>${glossary}</w:p></w:docPartBody></w:docPart></w:docParts></w:glossaryDocument>`
          ),
        }),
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
    author: 'Bea',
    modules: [reviewModule()],
  });
  if (!editor.surface) throw new Error('surface failed to mount');
  editors.push(editor);
  return editor;
}

/** How many times the body holds each mark. */
function counts(editor: DocxEditorInstance, marks: readonly string[]): number[] {
  const xml = serializeOoxmlPart(editor.surface!.session.part());
  return marks.map((mark) => xml.split(mark).length - 1);
}

function rejectAll(editor: DocxEditorInstance): void {
  for (const item of editor.getReviewItems()) {
    if (item.kind === 'revision') {
      expect(editor.rejectReviewItem(item.key).ok).toBe(true);
    }
  }
}

const REPLACE = {
  value: (editor: DocxEditorInstance) => {
    const surface = editor.surface!;
    const id = surface.layout().contentControls?.[0]?.id;
    expect(surface.contentControls.setValue(id!, 'Party b')).toBe(true);
  },
  typing: (editor: DocxEditorInstance, [paragraph, offset]: readonly [number, number]) => {
    const surface = editor.surface!;
    const paragraphId = surface.session.paragraphIds()[paragraph]!;
    const end = offset + 'Click or tap here to enter text.'.length;
    surface.setSelection({
      anchor: { paragraphId, offset },
      head: { paragraphId, offset: end },
    });
    for (const character of 'Jo') surface.type(character);
  },
} as const;

describe('marks inside a prompt that a suggestion replaces', () => {
  for (const item of CASES) {
    for (const [how, replace] of Object.entries(REPLACE)) {
      test(`${item.name}: ${how}, reject, and reject after a save, keep each mark once`, async () => {
        const once = item.marks.map(() => 1);
        const editor = open(docx(item.body));
        expect(editor.setEditingMode('suggesting').ok).toBe(true);
        replace(editor, item.at);
        expect(counts(editor, item.marks)).toEqual(once);

        // The glossary keeps the prompt's words, not the marks the body keeps
        const saved = new Uint8Array(await editor.save());
        const glossary = strFromU8(unzipSync(saved)['word/glossary/document.xml']!);
        expect(glossary).toContain('or tap her');
        for (const mark of item.marks) expect(glossary).not.toContain(mark);

        rejectAll(editor);
        expect(serializeOoxmlPart(editor.surface!.session.part())).toContain('or tap her');
        expect(counts(editor, item.marks)).toEqual(once);

        const reopened = open(saved);
        rejectAll(reopened);
        expect(counts(reopened, item.marks)).toEqual(once);
      });
    }
  }
});

/** The body's words and marks in order: `"Prompt: "`, `start 0`, `bookmark 5`, and so on. */
function sketch(xml: string): string[] {
  const NAMES: Record<string, string> = {
    commentRangeStart: 'start',
    commentRangeEnd: 'end',
    commentReference: 'reference',
    bookmarkStart: 'bookmark',
    bookmarkEnd: 'bookmark end',
  };
  const found = xml.matchAll(/<w:t(?: [^>]*)?>([^<]*)<\/w:t>|<w:(\w+) w:id="(\d+)"[^>]*\/>/g);
  return [...found].flatMap(([, text, name, id]) =>
    text !== undefined ? [text] : NAMES[name!] ? [`${NAMES[name!]} ${id}`] : []
  );
}

describe('a prompt shown again from a block an earlier build wrote', () => {
  const BOOKMARK = '<w:bookmarkStart w:id="5" w:name="block"/><w:bookmarkEnd w:id="5"/>';
  const OTHER =
    '<w:commentRangeStart w:id="9"/><w:commentRangeEnd w:id="9"/><w:r><w:commentReference w:id="9"/></w:r>';
  const PROMPT = ['Click ', 'or tap her', 'e to enter text.'];
  const AFTER = ['end 0', 'reference 0'];
  /** The control holds Ana's pending value, and, unless `lacks`, the comment's end after it. */
  const older = (inBlock: string, lacks = false) =>
    docx(
      `<w:p>${START}${run('Prompt: ')}<w:sdt><w:sdtPr><w:placeholder><w:docPart w:val="Prompt1"/>` +
        '</w:placeholder><w:text/></w:sdtPr><w:sdtContent>' +
        '<w:ins w:id="1" w:author="Ana" w:date="2026-01-02T00:00:00Z">' +
        `${run('Party b')}</w:ins>${lacks ? '' : END + REFERENCE}</w:sdtContent></w:sdt></w:p>`,
      prompt(inBlock)
    );
  const SHAPES = [
    {
      name: "the comment's end and reference, which the body holds: once, at the prompt's end",
      file: older(END + REFERENCE),
      shows: [...PROMPT, ...AFTER],
    },
    {
      name: "the comment's end and reference, which the body lacks: from the block",
      file: older(END + REFERENCE, true),
      shows: [PROMPT[0]!, PROMPT[1]!, ...AFTER, PROMPT[2]!],
    },
    {
      name: "a bookmark of the glossary's own: not in the body",
      file: older(BOOKMARK),
      shows: [...PROMPT, ...AFTER],
    },
    {
      name: 'a comment the file does not hold: not in the body',
      file: older(OTHER),
      shows: [...PROMPT, ...AFTER],
    },
  ];

  for (const shape of SHAPES) {
    test(`${shape.name}, after a reject, a save and reopen, and a save`, async () => {
      const shows = ['start 0', 'Prompt: ', ...shape.shows];
      const editor = open(shape.file);
      rejectAll(editor);
      expect(sketch(serializeOoxmlPart(editor.surface!.session.part()))).toEqual(shows);

      const reopened = open(new Uint8Array(await editor.save()));
      expect(sketch(serializeOoxmlPart(reopened.surface!.session.part()))).toEqual(shows);
      const again = strFromU8(
        unzipSync(new Uint8Array(await reopened.save()))['word/document.xml']!
      );
      expect(sketch(again)).toEqual(shows);
    });
  }
});
