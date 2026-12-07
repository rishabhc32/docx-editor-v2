// Another person's discussion that ends inside a control's prompt (found by a random room
// session). The load read the discussion's end and reference as part of the prompt, so a value
// or typed text that replaced the prompt hid them with it, and an accept removed them for good:
// the discussion lost its end and its reference. The editor alone keeps zero-length markers and
// discussion anchors beside a value (`valueContent`), and the room keeps the markers it puts in a
// prompt itself; a file's markers now stay too, as a block prompt's do.

import { describe, expect, test } from 'bun:test';
import { contentControlsIn } from '../../../store/package/content-control-nodes.ts';
import { serializeOoxmlPart } from '../../../store/package/ooxml-tree.ts';
import { applyTreeOp } from '../../../store/store/tree-op-apply.ts';
import { orderedCardSeen } from '../change/apply-decide.ts';
import { openOrderedWordFile } from '../client/open.ts';
import { orderedPackageBytes } from '../compose/package.ts';
import { loadOrderedPackage } from '../load/load.ts';
import type { OrderedDocument } from '../model/types.ts';
import { addressOf, apply, at, BODY, EDIT, opens, partsOf } from './change-apply-fixture.ts';
import { docx, MATRIX_EXTRAS, p, packageOf, t } from './word-fixtures.ts';

/** Cara's discussion (`w:id` 0) starts before the control and ends inside its prompt. */
const FILE = docx(
  p(
    '<w:commentRangeStart w:id="0"/>' +
      t('Prompt: ') +
      '<w:sdt><w:sdtPr><w:showingPlcHdr/><w:text/></w:sdtPr><w:sdtContent>' +
      t('Click or tap her') +
      '<w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r>' +
      t('e to enter text.') +
      '</w:sdtContent></w:sdt>' +
      t(' After.')
  ) + p(t('Next.')),
  MATRIX_EXTRAS
);

const END = '<w:commentRangeEnd w:id="0"/>';
const REFERENCE = '<w:commentReference w:id="0"/>';

/** How many times the body holds the discussion's end and its reference. */
const markers = (xml: string) => [xml.split(END).length - 1, xml.split(REFERENCE).length - 1];

/** Bob's change that replaces the prompt: a control value, or typing in the prompt. */
function replaced(doc: OrderedDocument, how: 'value' | 'typing'): string {
  const [control] = opens(doc, 'sdt');
  if (!control) {
    throw new Error('no control');
  }

  const { suggestions } =
    how === 'value'
      ? apply(
          doc,
          'bob:1',
          {
            kind: 'control-value',
            ...EDIT,
            control: addressOf(control),
            value: { kind: 'text', text: 'Party b' },
          },
          'Bob'
        )
      : apply(
          doc,
          'bob:1',
          { kind: 'insert', ...EDIT, place: at(doc, 0, 9), text: 'Party b' },
          'Bob'
        );
  const [suggestion] = suggestions;
  if (!suggestion) {
    throw new Error('no suggestion');
  }

  return suggestion;
}

describe("another person's discussion that ends inside a control's prompt", () => {
  test('the editor alone keeps its end and reference beside a value', () => {
    const part = loadOrderedPackage(packageOf(FILE)).stories.get(BODY)?.part;
    const control = part ? contentControlsIn(part.root)[0] : undefined;
    if (!part || !control) {
      throw new Error('no control');
    }

    const value = { kind: 'text', text: 'Party b' } as const;
    const result = applyTreeOp(part, {
      op: 'setContentControlValue',
      controlId: control.node.id,
      value,
    });
    if (!result.ok) {
      throw new Error(result.reason);
    }

    // The value goes before them, so the discussion's range covers it (`withValueRun`)
    const xml = serializeOoxmlPart(result.part);
    expect(markers(xml)).toEqual([1, 1]);
    expect(xml.indexOf('Party b')).toBeLessThan(xml.indexOf(END));
  });

  for (const how of ['value', 'typing'] as const) {
    test(`a party's ${how} keeps its end and reference, pending and decided both ways`, () => {
      for (const status of ['pending', 'accepted', 'rejected'] as const) {
        const { document: doc, base } = openOrderedWordFile(FILE, { file: 1 });
        const suggestion = replaced(doc, how);
        if (status !== 'pending') {
          const card = orderedCardSeen(doc, suggestion);
          if (!card) {
            throw new Error('no card');
          }

          apply(
            doc,
            'olive:1',
            { kind: 'decide', cards: [{ suggestions: card }], status },
            'Olive'
          );
        }

        const [body = ''] = partsOf(doc);
        expect({ status, markers: markers(body) }).toEqual({ status, markers: [1, 1] });
        expect(body).toContain(status === 'rejected' ? 'Click or tap her' : 'Party b');
        if (status !== 'rejected') {
          expect(body.indexOf('Party b')).toBeLessThan(body.indexOf(END));
        }

        // The save reopens with the same body
        const reopened = openOrderedWordFile(orderedPackageBytes(doc, base), { file: 2 });
        expect(partsOf(reopened.document)[0]).toBe(body);
      }
    });
  }
});

describe("another person's discussion that ends at the end of a control's words", () => {
  /** The control shows "Acme"; the discussion ends after it, inside the control. */
  const VALUED = docx(
    p(
      '<w:commentRangeStart w:id="0"/>' +
        t('Party: ') +
        '<w:sdt><w:sdtPr><w:text/></w:sdtPr><w:sdtContent>' +
        t('Acme') +
        '<w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r>' +
        '</w:sdtContent></w:sdt>'
    ),
    MATRIX_EXTRAS
  );

  test('a new value goes before its end and reference, as the editor alone puts it', () => {
    const { document: doc } = openOrderedWordFile(VALUED, { file: 1 });
    const [control] = opens(doc, 'sdt');
    if (!control) {
      throw new Error('no control');
    }

    const value = { kind: 'text', text: 'Party b' } as const;
    apply(
      doc,
      'bob:1',
      { kind: 'control-value', ...EDIT, control: addressOf(control), value },
      'Bob'
    );
    const [body = ''] = partsOf(doc);
    expect(markers(body)).toEqual([1, 1]);
    expect(body.indexOf('>Acme</w:delText>')).toBeLessThan(body.indexOf('Party b'));
    expect(body.indexOf('Party b')).toBeLessThan(body.indexOf(END));
  });
});
