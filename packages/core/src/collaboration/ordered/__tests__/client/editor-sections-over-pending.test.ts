// Edits over another person's pending section record, with real editors in one ordered room and
// in the editor alone. Cy suggests margins; Olive then breaks a section and undoes it, or sets
// the page size and decides Cy's suggestion; or Bob presses Enter in the paragraph that ends
// Cy's section. Every copy ends as the room, and the room's save says what the editor's own says:
// each section's properties, and who holds its change record.

import { afterEach, describe, expect, test } from 'bun:test';
import { createDocxEditor } from '../../../../editor/docx-editor.ts';
import { collectSectionPropertyNodes } from '../../../../store/package/hf-references.ts';
import { readOoxmlPackage } from '../../../../store/package/ooxml-package.ts';
import { suggestionsOnlyPolicy } from '../../room/suggestions-only.ts';
import { docx, p, t } from '../word-fixtures.ts';
import {
  caretAt,
  closeAll,
  editorTexts,
  join,
  localRoom,
  ORGANISER,
  settle,
  type Editor,
} from './editor-harness.ts';
import { reviewTestModule } from './review-module.ts';
import { converged } from './sections-fixtures.ts';

afterEach(closeAll);

const FILE = docx(
  p(t('First paragraph.')) +
    p(t('Second paragraph.')) +
    '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/>' +
    '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708"' +
    ' w:footer="708" w:gutter="0"/><w:pgNumType w:start="5"/><w:cols w:num="2" w:space="720"/>' +
    '<w:docGrid w:linePitch="360"/></w:sectPr>'
);

/** Each section of a save: its properties, then the author of its change record, if any. */
function sectionsOf(bytes: Uint8Array): string[][] {
  const read = readOoxmlPackage(bytes, {});
  if (!read.ok) {
    throw new Error(read.reason);
  }

  const main = read.package.parts.get(read.package.mainDocumentPart);
  if (!main) {
    throw new Error('no main part');
  }

  return collectSectionPropertyNodes(main.root).map((section) =>
    (section?.children ?? []).flatMap((child) => {
      if (child.kind === 'textValue') {
        return [];
      }

      const attributes = child.attributes
        .filter((a) => child.localName !== 'sectPrChange' || a.localName === 'author')
        .map((a) => `${a.localName}=${a.value}`)
        .sort();
      return [[child.localName, ...attributes].join(' ')];
    })
  );
}

/** Decide the first revision card, or the first of `author`'s, as the organiser does. */
function decide(editor: Editor, decision: 'accept' | 'reject', author?: string): void {
  const card = editor
    .getReviewItems()
    .find((item) => item.kind === 'revision' && (author === undefined || item.author === author));
  if (!card) {
    throw new Error('no card');
  }

  const done =
    decision === 'accept' ? editor.acceptReviewItem(card.key) : editor.rejectReviewItem(card.key);
  expect(done.ok).toBe(true);
}

/** Olive's steps after Cy's suggestion, on her editor. */
const STEPS: Readonly<Record<string, (editor: Editor) => void>> = {
  'a section break, undone': (editor) => {
    expect(editor.surface?.insertSectionBreak('nextPage')).toBe(true);
    editor.surface?.undo();
  },
  "the page size, then Cy's margins rejected": (editor) => {
    const page = { pageWidthTwips: 11906, pageHeightTwips: 16838 };
    expect(editor.surface?.setSectionProperties(page)).toBe(true);
    decide(editor, 'reject');
  },
  "the page size, then Cy's margins accepted": (editor) => {
    const page = { pageWidthTwips: 11906, pageHeightTwips: 16838 };
    expect(editor.surface?.setSectionProperties(page)).toBe(true);
    decide(editor, 'accept');
  },
};

const MARGINS = { marginTopTwips: 2880 };

/** Put the editor's caret in its first paragraph, at `offset`. */
function caretIn(editor: Editor, offset: number): void {
  const [first] = editor.surface?.session.paragraphIds() ?? [];
  if (first === undefined) {
    throw new Error('no paragraph');
  }

  const place = { paragraphId: first, offset };
  editor.surface?.setSelection({ anchor: place, head: place });
}

/** The editor alone: Cy's suggestion, then Olive's steps with tracking off; its save. */
async function alone(step: (editor: Editor) => void): Promise<Uint8Array> {
  const container = document.createElement('div');
  document.body.append(container);
  const editor = createDocxEditor({
    container,
    document: FILE,
    author: 'Cy',
    mode: 'suggesting',
    modules: [reviewTestModule()],
  });
  try {
    expect(editor.surface?.setSectionProperties(MARGINS)).toBe(true);
    editor.surface?.setAuthor('Olive');
    editor.surface?.setEditingMode('edit');
    caretIn(editor, 5);
    step(editor);
    return new Uint8Array(await editor.save());
  } finally {
    editor.destroy();
    container.remove();
  }
}

describe("the organiser's direct section edits over another person's pending record", () => {
  for (const [label, step] of Object.entries(STEPS)) {
    test(`${label}: the room says what the editor alone says`, async () => {
      const own = sectionsOf(await alone(step));
      const room = localRoom(FILE, { policy: suggestionsOnlyPolicy() });
      const review = reviewTestModule();
      const cy = await join(room, 'Cy', { wordFile: FILE, review });
      const olive = await join(room, 'Olive', {
        mode: 'edit',
        login: ORGANISER,
        wordFile: FILE,
        review,
      });
      expect(cy.editor.surface?.setSectionProperties(MARGINS)).toBe(true);
      await settle();
      converged(room, cy, olive);
      caretAt(olive, 0, 5);
      step(olive.editor);
      await settle();
      converged(room, cy, olive);
      for (const person of [cy, olive]) {
        expect(sectionsOf(new Uint8Array(await person.editor.save()))).toEqual(own);
      }
    });
  }
});

/** Two sections; the first ends at the mark of its paragraph. */
const ENDS_AT_MARK = docx(
  p(
    t('Notes: first section.'),
    '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440"' +
      ' w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr>'
  ) +
    p(t('Second section.')) +
    '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr>'
);

/** Bob's Enter after "Notes: " (7), then the organiser's decision on it, if any. */
type EnterEnd = 'pending' | 'reject' | 'accept';

/** The editor alone: Cy's margins for the first section, Bob's Enter in it, Olive's decision. */
async function enterAlone(end: EnterEnd): Promise<Uint8Array> {
  const container = document.createElement('div');
  document.body.append(container);
  const editor = createDocxEditor({
    container,
    document: ENDS_AT_MARK,
    author: 'Cy',
    mode: 'suggesting',
    modules: [reviewTestModule()],
  });
  try {
    caretIn(editor, 0);
    expect(editor.surface?.setSectionProperties(MARGINS)).toBe(true);
    editor.surface?.setAuthor('Bob');
    caretIn(editor, 7);
    editor.surface?.splitParagraph();
    if (end !== 'pending') {
      editor.surface?.setAuthor('Olive');
      decide(editor, end, 'Bob');
    }

    return new Uint8Array(await editor.save());
  } finally {
    editor.destroy();
    container.remove();
  }
}

// Enter leaves a section's own record on the mark that ends the section, so Bob's new mark holds
// nothing of Cy's, and taking it back leaves her page setup as it was
describe("a party's Enter in the paragraph that ends another person's pending section", () => {
  for (const end of ['pending', 'reject', 'accept'] as const) {
    test(`Bob's Enter, ${end}: the room says what the editor alone says`, async () => {
      const own = sectionsOf(await enterAlone(end));
      const room = localRoom(ENDS_AT_MARK, { policy: suggestionsOnlyPolicy() });
      const review = reviewTestModule();
      const cy = await join(room, 'Cy', { wordFile: ENDS_AT_MARK, review });
      const bob = await join(room, 'Bob', { wordFile: ENDS_AT_MARK, review });
      const olive = await join(room, 'Olive', {
        mode: 'edit',
        login: ORGANISER,
        wordFile: ENDS_AT_MARK,
        review,
      });
      caretAt(cy, 0, 0);
      expect(cy.editor.surface?.setSectionProperties(MARGINS)).toBe(true);
      await settle();
      caretAt(bob, 0, 7);
      bob.editor.surface?.splitParagraph();
      await settle();
      converged(room, cy, bob, olive);
      if (end !== 'pending') {
        decide(olive.editor, end, 'Bob');
        await settle();
        converged(room, cy, bob, olive);
      }

      const joined = end === 'reject';
      expect(editorTexts(olive)).toEqual(
        joined
          ? ['Notes: first section.', 'Second section.']
          : ['Notes: ', 'first section.', 'Second section.']
      );
      for (const person of [cy, bob, olive]) {
        expect(sectionsOf(new Uint8Array(await person.editor.save()))).toEqual(own);
      }
    });
  }
});
