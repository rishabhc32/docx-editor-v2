// Taking back an Enter that split a link, after another person gave the first part a new target
// (found by a random room session). The new link sits between the two parts, so joining them
// again put it inside the old link: a nested `w:hyperlink` that the engine never writes. The two
// parts now stay, as a decision on the Enter leaves them (and the engine's reject of the Enter
// does). With nothing between them, a take-back still leaves one link.

import { describe, expect, test } from 'bun:test';
import { serializeOoxmlPart } from '../../../store/package/ooxml-tree.ts';
import { orderedCardSeen } from '../change/apply-decide.ts';
import { openOrderedWordFile } from '../client/open.ts';
import { composeOrderedPart } from '../compose/compose.ts';
import { orderedPackageBytes } from '../compose/package.ts';
import type { OrderedDocument } from '../model/types.ts';
import {
  addressOf,
  apply,
  APPLY_FILE,
  at,
  BODY,
  DIRECT,
  EDIT,
  opens,
  textOf,
} from './change-apply-fixture.ts';
import { checkFold, mediaStore } from './fold-check.ts';

const bodyOf = (doc: OrderedDocument) => serializeOoxmlPart(composeOrderedPart(doc, BODY).part);

/** Whether a `w:hyperlink` holds another one. */
const nested = (xml: string) => /<w:hyperlink\b(?:(?!<\/w:hyperlink>).)*<w:hyperlink\b/.test(xml);

const links = (xml: string) => xml.split('<w:hyperlink ').length - 1;

/** The Enter in the link ("See the| terms."), by Ana or the organiser; its suggestion id. */
function split(mode: typeof EDIT | typeof DIRECT = EDIT) {
  const { document: doc, base } = openOrderedWordFile(APPLY_FILE, { file: 1 });
  const author = mode === EDIT ? 'Ana' : 'Olive';
  const [enter] = apply(
    doc,
    'enter:1',
    { kind: 'split', ...mode, place: at(doc, 1, 7) },
    author
  ).suggestions;
  if (!enter) {
    throw new Error('no Enter');
  }

  return { doc, base, enter, author };
}

/** Cy's new target for the link's first part: its words struck, a new link inserted after. */
function retarget(doc: OrderedDocument): void {
  const [first] = opens(doc, 'hyperlink');
  if (!first) {
    throw new Error('no link');
  }

  apply(
    doc,
    'cy:1',
    { kind: 'link-target', ...EDIT, link: addressOf(first), anchor: 'Terms' },
    'Cy'
  );
}

/** The body after the organiser rejects the Enter: the two parts stay. */
function rejected(): string {
  const { doc, enter } = split();
  retarget(doc);
  const card = orderedCardSeen(doc, enter);
  if (!card) {
    throw new Error('no card');
  }

  apply(
    doc,
    'olive:1',
    { kind: 'decide', cards: [{ suggestions: card }], status: 'rejected' },
    'Olive'
  );
  return bodyOf(doc);
}

describe("an Enter taken back after another person's new link between its two parts", () => {
  test('the take-back keeps the parts side by side, as a reject does, and reopens so', async () => {
    const { doc, base, enter } = split();
    retarget(doc);
    apply(doc, 'enter:2', { kind: 'retract', suggestions: [enter] });
    const body = bodyOf(doc);
    expect(nested(body)).toBe(false);
    expect(links(body)).toBe(3);
    expect(body).toBe(rejected());

    const reopened = openOrderedWordFile(orderedPackageBytes(doc, base), { file: 2 });
    expect(bodyOf(reopened.document)).toBe(body);
    await checkFold(doc, base, mediaStore(base), 'kept parts');
  });

  test("Ana's delete of her own Enter keeps them too", () => {
    const { doc } = split();
    retarget(doc);
    const end = textOf(doc, 1).length;
    apply(doc, 'enter:2', { kind: 'delete', ...EDIT, from: at(doc, 1, end), to: at(doc, 2, 0) });
    const body = bodyOf(doc);
    expect(nested(body)).toBe(false);
    expect(body).toBe(rejected());
  });

  test("the organiser's undo of a direct Enter keeps them too, and its redo splits again", () => {
    const { doc, enter } = split(DIRECT);
    retarget(doc);
    const before = bodyOf(doc);
    apply(doc, 'olive:2', { kind: 'revert', suggestions: [enter], status: 'rejected' }, 'Olive');
    expect(nested(bodyOf(doc))).toBe(false);
    expect(links(bodyOf(doc))).toBe(3);
    apply(doc, 'olive:3', { kind: 'revert', suggestions: [enter], status: 'accepted' }, 'Olive');
    expect(bodyOf(doc)).toBe(before);
  });

  test('with nothing between the parts, a take-back leaves one link again', () => {
    const { doc, enter } = split();
    apply(doc, 'enter:2', { kind: 'retract', suggestions: [enter] });
    expect(links(bodyOf(doc))).toBe(1);
    expect(textOf(doc, 1)).toBe('See the terms.');
  });
});
