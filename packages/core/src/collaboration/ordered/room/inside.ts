// Whether a party's change goes inside another person's pending insertion or deletion, where
// Word nests it in theirs: at a caret before the change applies, and where its items landed or
// its format records went once it applied.

import { isBlockToken } from '../compose/blocks.ts';
import type { OrderedChangeOutcome } from '../change/apply.ts';
import type { OrderedCaret, OrderedTouched } from '../change/targets.ts';
import {
  isHidden,
  isPending,
  isSplitEdge,
  madeBy,
  moverOf,
  pendingByOther,
  writesRecord,
} from '../model/document.ts';
import type { OrderedMaker } from '../model/person.ts';
import { textBoxesShow, textBoxObjectOf } from '../model/text-boxes.ts';
import {
  isUnit,
  type OrderedDocument,
  type OrderedItem,
  type OrderedStory,
} from '../model/types.ts';

/**
 * Other people's pending suggestions that inserted an item or a container around it. With no
 * maker, everyone's: a direct edit is no one's suggestion, so every pending one is another's.
 * The edge Enter put in to split a link or a control carries the Enter's suggestion, which is no
 * insertion of the container: Word marks only the new paragraph mark.
 */
export function insertedByOthers(
  doc: OrderedDocument,
  maker: OrderedMaker | null,
  item: OrderedItem
): string[] {
  const other = (id: string) =>
    maker === null ? isPending(doc, id) : pendingByOther(doc, id, maker);
  const out: string[] = [];
  if (item.by !== null && !isSplitEdge(item) && other(item.by)) {
    out.push(item.by);
  }

  for (const id of item.within.by) {
    if (other(id)) {
      out.push(id);
    }
  }

  return out;
}

/**
 * Whether another person's pending deletion strikes the item itself: their `w:del` around its run,
 * or a row they struck.
 */
export function struckByOthers(
  doc: OrderedDocument,
  maker: OrderedMaker,
  item: OrderedItem
): boolean {
  for (const id of item.dels) {
    if (pendingByOther(doc, id, maker)) {
      return true;
    }
  }

  return false;
}

/** The shown mark that ends the paragraph an item is in: the one Enter there copies. */
export function paragraphMarkOf(
  doc: OrderedDocument,
  story: OrderedStory,
  from: OrderedItem
): OrderedItem | null {
  for (let at: OrderedItem | null = from; at !== null; at = story.tree.next(at)) {
    if (at.kind === 'mark' && !isHidden(doc, at)) {
      return at;
    }
  }

  return null;
}

/**
 * Whether a row, a cell, a table, a note, a text box or a block control that `id` inserted holds
 * an item (`within`).
 */
const heldByNew = (item: OrderedItem, id: string): boolean =>
  item.within.by.includes(id) || (item.quiet && item.by === id);

/**
 * The open items of the controls and links that hold what comes right after an item, in its
 * paragraph: from a container's open item on, up to its close item.
 */
function containersAfter(
  doc: OrderedDocument,
  story: OrderedStory,
  from: OrderedItem
): OrderedItem[] {
  const out: OrderedItem[] = [];
  let depth = 0;
  for (let item: OrderedItem | null = from; item !== null; item = story.tree.prev(item)) {
    if ((item.kind === 'mark' && !isHidden(doc, item)) || isBlockToken(item)) {
      break;
    }

    if ((item.kind !== 'open' && item.kind !== 'close') || isHidden(doc, item)) {
      continue;
    }

    if (item.kind === 'close') {
      depth += 1;
    } else if (depth > 0) {
      depth -= 1;
    } else {
      out.push(item);
    }
  }

  return out;
}

/** Whether an item is in the Word file: not a marker with no width, not hidden. */
const shows = (doc: OrderedDocument, item: OrderedItem): boolean =>
  item.kind !== 'zero' && !isHidden(doc, item);

/**
 * A caret as the Word file has it. A hidden item at it (words their author took back, a rejected
 * insertion) is in no Word file, and the engine types at a place in it by the shown items around
 * it: those are the caret's sides, as `landingOf` reads the new run once applied.
 */
function shownCaret(doc: OrderedDocument, story: OrderedStory, caret: OrderedCaret): OrderedCaret {
  if (!isHidden(doc, caret.at)) {
    return caret;
  }

  let before = caret.before;
  while (before !== null && !shows(doc, before)) {
    before = story.tree.prev(before);
  }

  let at = story.tree.next(caret.at);
  while (at !== null && !shows(doc, at)) {
    at = story.tree.next(at);
  }

  return at === null ? caret : { before, at };
}

/**
 * Whether a caret's new items go inside another person's pending insertion, where Word nests
 * them in it: between two of its units (one run of theirs), in a row, a cell, a table, a note, a
 * text box or a block control it made around the caret's paragraph, or in a control or a link it
 * made, from its start on, whatever the words there are. A caret is where the change's new items
 * go: past struck text, as the engine types there (`OrderedCaret`). Beside their paragraph mark,
 * past a link's or a control's end, or between their deletion and their insertion, the new run
 * sits beside their suggestions, as the host's check reads the Word file.
 * With no maker, inside anyone's (`insertedByOthers`): a direct edit there is typed into that
 * insertion as its author's (`directInsert`), as Word extends a tracked insertion with untracked
 * typing, so it makes no suggestion of its own.
 */
export function caretInside(
  doc: OrderedDocument,
  maker: OrderedMaker | null,
  story: OrderedStory | null,
  caret: OrderedCaret
): boolean {
  const { before, at } = story === null ? caret : shownCaret(doc, story, caret);
  if (before !== null && isUnit(before) && isUnit(at)) {
    const around = new Set(insertedByOthers(doc, maker, at));
    if (insertedByOthers(doc, maker, before).some((id) => around.has(id))) {
      return true;
    }
  }

  if (story === null) {
    return false;
  }

  const mark = paragraphMarkOf(doc, story, at);
  if (mark !== null && insertedByOthers(doc, maker, mark).some((id) => heldByNew(mark, id))) {
    return true;
  }

  return (
    before !== null &&
    containersAfter(doc, story, before).some(
      (open) => insertedByOthers(doc, maker, open).length > 0
    )
  );
}

/** The caret a run of a suggestion's new items sits at, from its first item; null inside it. */
function landingOf(
  doc: OrderedDocument,
  story: OrderedStory,
  first: OrderedItem,
  id: string
): OrderedCaret | null {
  let before = story.tree.prev(first);
  while (before !== null && !shows(doc, before)) {
    before = story.tree.prev(before);
  }

  if (before?.by === id) {
    return null;
  }

  let at = story.tree.next(first);
  while (at !== null && (!shows(doc, at) || at.by === id)) {
    at = story.tree.next(at);
  }

  return at === null ? null : { before, at };
}

/**
 * Whether a party's edit reached inside another person's pending insertion or deletion, once
 * applied: new items landed in it (`caretInside` at each run), it struck an item of theirs or
 * one in a container they made, it typed or struck words in the text box of an object they
 * struck, it wrote a record in the text box of an object they moved away, or it wrote a format
 * record in a run of theirs. At a prompt the edits place and strike by the prompt's rules, and
 * at a link's or a control's start they place beside it or in it by the placement rules, not by
 * the caret or the range, so the checks before the apply leave them; a deletion and a join are
 * judged here alone, by what they struck. A format that changes nothing there writes no record,
 * so the host's check finds nothing of the party's in their revision mark.
 */
export function appliedNested(
  doc: OrderedDocument,
  maker: OrderedMaker,
  touched: OrderedTouched,
  outcome: OrderedChangeOutcome
): boolean {
  const story = touched.story;
  if (story === null) {
    return false;
  }

  // A text box's content is inside its object's run: in an object another person struck (their
  // deletion, a move's source), words typed or struck go inside their `w:del` or `w:moveFrom`,
  // and an accept of it takes them away undecided, as a struck object over theirs would
  const object = textBoxObjectOf(doc, story.name);
  const inStruckBox = object !== null && struckByOthers(doc, maker, object);

  // The engine decides a format or property record inside `w:moveFrom` with the move (apart
  // only from a text insertion or deletion), and no card holds a record in the text box of an
  // object another person moved away with their move: neither could be decided alone
  const mover = object === null ? null : moverOf(doc, object);
  const inMovedAwayBox = mover !== null && pendingByOther(doc, mover, maker);

  for (const id of outcome.suggestions) {
    if (!madeBy(doc, id, maker)) {
      continue;
    }

    for (const item of doc.labelled.get(id) ?? []) {
      // A deletion record of theirs on an item another person inserted, or in a container they
      // made: Word writes the `w:del` inside their insertion. In any story: a struck note
      // reference strikes the note's text too. A struck object wraps the insertions and
      // deletions its text boxes show, and an accept of it takes them away undecided
      if (
        item.dels.includes(id) &&
        (insertedByOthers(doc, maker, item).length > 0 ||
          textBoxesShow(
            doc,
            item,
            (inner) =>
              insertedByOthers(doc, maker, inner).length > 0 || struckByOthers(doc, maker, inner)
          ))
      ) {
        return true;
      }

      if (!story.tree.has(item)) {
        continue;
      }

      if (inStruckBox && !isHidden(doc, item) && (item.by === id || item.dels.includes(id))) {
        return true;
      }

      if (inMovedAwayBox && !isHidden(doc, item) && writesRecord(item, id)) {
        return true;
      }

      // A format record of theirs in a run of another person's `w:ins` or `w:del`, where Word
      // nests it. One on their own new words writes none (`untracked`), and a unit that a new
      // row's or note's own marker covers (`quiet`) has no `w:ins` of its own
      const formats =
        isUnit(item) &&
        item.fmts.some(
          (r) => r.suggestion === id && (r.kind !== 'properties' || r.untracked !== true)
        );
      const inserted = item.by !== null && !item.quiet && pendingByOther(doc, item.by, maker);
      if (formats && (inserted || struckByOthers(doc, maker, item))) {
        return true;
      }

      if (item.by !== id) {
        continue;
      }

      // A row, a cell or a table lands where its labels say (`within`), and so does what one of
      // its own holds; a run of words at a caret
      if (insertedByOthers(doc, maker, item).length > 0) {
        return true;
      }

      const held = isBlockToken(item) || heldByNew(item, id);
      const landing = held ? null : landingOf(doc, story, item, id);
      if (landing !== null && caretInside(doc, maker, story, landing)) {
        return true;
      }
    }
  }

  return false;
}
