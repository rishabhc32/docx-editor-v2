// One suggestion's review card, found from its own items and their neighbours, so a decision
// costs what its card and the units around it hold, not what the document holds.

import { sameEditingMoment } from '../../store/store/tree-op-tracked-adjacency.ts';
import { isNotesStory, leftOutNoteItems } from './compose/note-references.ts';
import { promptUnitHidden } from './compose/paragraph.ts';
import { isSectionItem } from './compose/sections.ts';
import {
  innermostNewContainer,
  inserter,
  isHidden,
  isPending,
  moverOf,
  oneMaker,
  storyOfItem,
  writesRecord,
} from './model/document.ts';
import { OrderedRefusal } from './model/refusal.ts';
import { textBoxesOfAtom, textBoxGone, textBoxObjectOf } from './model/text-boxes.ts';
import type { OrderedDocument, OrderedItem, OrderedStory } from './model/types.ts';

/** One review card: the pending suggestions one decision applies to. @public */
export interface OrderedCard {
  /** The card's first suggestion, by creation order. */
  readonly id: string;
  /** Its suggestions, by creation order. */
  readonly suggestions: readonly string[];
  /** The first suggestion's author. */
  readonly author: string;
}

/** The pending suggestions that change an item without inserting it. */
export function changers(doc: OrderedDocument, item: OrderedItem): string[] {
  const out = new Set<string>();
  for (const id of item.dels) {
    if (isPending(doc, id)) {
      out.add(id);
    }
  }

  for (const record of item.fmts) {
    if (isPending(doc, record.suggestion)) {
      out.add(record.suggestion);
    }
  }

  for (const record of item.props) {
    if (isPending(doc, record.suggestion)) {
      out.add(record.suggestion);
    }
  }

  return [...out];
}

export const authorOf = (doc: OrderedDocument, id: string): string =>
  doc.suggestions.get(id)?.attribution.author ?? '';

/**
 * A unit a card can sit on: what shows, with a width or a paragraph's or container's edge. A
 * link's edge is none: Word and the editor mark a link's words, never the link (no `w:ins` holds
 * one), so a card reads the same live, where the room labels the edges, and after a reopen.
 */
export const isCardUnit = (doc: OrderedDocument, item: OrderedItem): boolean =>
  item.kind !== 'zero' && item.token !== 'hyperlink' && !isOrderedItemHidden(doc, item);

/**
 * Whether an item shows nowhere now: hidden for good (`isHidden`: its container went, its author
 * took it back, a decision took it away), or a unit of a prompt that content took the place of
 * (`hiddenPrompt`). Cards read units by this rule, and a fold, which keeps such a prompt in the
 * glossary only, changes nothing it says.
 *
 * @public
 */
export function isOrderedItemHidden(doc: OrderedDocument, item: OrderedItem): boolean {
  return isHidden(doc, item) || hiddenPrompt(doc, item);
}

/**
 * A unit of a prompt that content took the place of. Word and the engine drop a prompt's runs,
 * with any suggestion on them, when content fills the control (placement rule 7), and a saved
 * file keeps the prompt in the glossary only, so a suggestion there shows on no card. Taking the
 * content back shows the prompt, and the card, again. A prompt's marks hide in the model
 * (`gone`). A control that such a prompt held goes with it, its prompt too.
 */
function hiddenPrompt(doc: OrderedDocument, item: OrderedItem): boolean {
  if (item.prompt !== true || (item.kind !== 'text' && item.kind !== 'atom')) return false;
  const story = storyOfItem(doc, item);
  return story !== null && promptUnitHidden(doc, story, item);
}

/**
 * One read of a document's cards: the units a card sits on, the same for the list
 * (`orderedCards`) and for one card (`orderedCardOf`). A note compose leaves out (its references
 * show nowhere) and a text box whose object went hold no unit, as a saved file has neither. Those
 * notes are read once, and only when a search reaches an item of a notes part.
 */
export class CardRead {
  /** The one pending insertion every unit of a suggestion sits in, by suggestion (`insideOne`). */
  readonly inside = new Map<string, string | null>();
  #leftOut: ReadonlySet<OrderedItem> | null = null;
  /** Whether each story read so far is a text box whose object went (`textBoxGone`). */
  readonly #boxesGone = new Map<OrderedStory, boolean>();
  /** The object that holds each story read so far, null for one that is no text box. */
  readonly #objects = new Map<OrderedStory, OrderedItem | null>();
  /** The move whose source an item is, by the item's move and deletions (`moverOf`). */
  readonly #movers = new Map<string, string | null>();

  constructor(readonly doc: OrderedDocument) {}

  /**
   * Whether an item is in a note compose leaves out (`leftOutNoteItems`) or in a text box whose
   * object went (`textBoxGone`).
   */
  isLeftOut(item: OrderedItem, story = storyOfItem(this.doc, item)): boolean {
    if (story === null) {
      return false;
    }

    if (isNotesStory(story)) {
      this.#leftOut ??= leftOutNoteItems(this.doc);
      return this.#leftOut.has(item);
    }

    let gone = this.#boxesGone.get(story);
    if (gone === undefined) {
      gone = textBoxGone(this.doc, story.name);
      this.#boxesGone.set(story, gone);
    }

    return gone;
  }

  /** The object whose text box a story is (`textBoxObjectOf`), or null. */
  objectOf(story: OrderedStory): OrderedItem | null {
    let object = this.#objects.get(story);
    if (object === undefined) {
      object = textBoxObjectOf(this.doc, story.name);
      this.#objects.set(story, object);
    }

    return object;
  }

  /** The pending move whose source an item is (`moverOf`), or null. */
  moverOf(item: OrderedItem): string | null {
    if (item.move === null || item.by !== null) {
      return null;
    }

    const key = `${item.move}|${item.dels.join(' ')}`;
    let mover = this.#movers.get(key);
    if (mover === undefined) {
      mover = moverOf(this.doc, item);
      this.#movers.set(key, mover);
    }

    return isPending(this.doc, mover) ? mover : null;
  }

  /** A unit a card can sit on: what shows (`isCardUnit`), outside what compose leaves out. */
  isUnit(item: OrderedItem, story?: OrderedStory | null): boolean {
    return isCardUnit(this.doc, item) && !this.isLeftOut(item, story);
  }

  /** Whether a suggestion is on no unit only because its items are in what compose leaves out. */
  onlyLeftOut(suggestion: string): boolean {
    let leftOut = false;
    for (const item of this.doc.labelled.get(suggestion) ?? []) {
      if (this.isUnit(item)) {
        return false;
      }

      leftOut ||= this.isLeftOut(item);
    }

    return leftOut;
  }
}

/**
 * Why a decision on a pending suggestion that is on no card is refused: it is only in a note
 * whose references show nowhere or in a text box whose object went, so neither the list nor a
 * saved file shows it.
 */
export const noCardRefusal = (suggestion: string): OrderedRefusal =>
  new OrderedRefusal(
    'hidden-target',
    `${suggestion} is only in a note or a text box that shows nowhere`
  );

const TABLE_CONTAINERS: ReadonlySet<string> = new Set(['tbl', 'tr', 'tc']);

/**
 * The innermost pending new row or cell around a unit, when the same author inserted it with
 * another suggestion than the unit's own (join 4). A table container's own edge is passed over:
 * a new column's cell in a new row keeps the column's card.
 */
export function ownContainer(doc: OrderedDocument, item: OrderedItem): string | null {
  const by = item.by;
  if (!isPending(doc, by)) {
    return null;
  }

  if (item.token !== undefined && TABLE_CONTAINERS.has(item.token)) return null;
  const container = innermostNewContainer(doc, item);
  if (container === null || container === by) {
    return null;
  }

  return oneMaker(doc, container, by) ? container : null;
}

/**
 * Whether a run of one person's units starts a whole row: a new row is a change of its own,
 * never inside the rows around it (join 3), as the host reads a row as its own paragraphs.
 */
export const startsRow = (item: OrderedItem): boolean =>
  item.kind === 'open' && item.token === 'tr';

/**
 * The one pending insertion every unit of `id` sits in, or null (kept in `read.inside`). The
 * body's own section counts as a unit in none.
 */
function insideOne(read: CardRead, id: string) {
  const known = read.inside.get(id);
  if (known !== undefined) return known;
  let one: string | null | undefined;
  for (const item of read.doc.labelled.get(id) ?? []) {
    if (!read.isUnit(item) && !isSectionItem(item)) {
      continue;
    }

    const by = inserter(read.doc, item);
    one = one === undefined || one === by ? by : null;
    if (one === null) break;
  }

  read.inside.set(id, one ?? null);
  return one ?? null;
}

/**
 * Whether change `id` on `unit` joins the card of `by`, the unit's inserter (join 1). A table's,
 * a row's or a cell's property record has no text, so the host reads it as a collapsed range,
 * which joins an insertion only when the whole change is inside it (`isInside`: a change on a
 * new row or on new cells only). A row height over another person's new cell keeps its own card.
 * So is a section's record on a paragraph mark: a page setup of another person's new section
 * only joins its card, and one that also changes other sections keeps its own, as in the editor
 * alone and Word, where a reject of it leaves the break (ECMA-376 Part 1, §17.13.5.32).
 */
export function joinsInsertion(read: CardRead, unit: OrderedItem, id: string, by: string): boolean {
  const propertyOnly =
    !unit.dels.includes(id) &&
    !unit.fmts.some((record) => record.suggestion === id) &&
    (unit.kind === 'mark'
      ? unit.props.every((record) => record.suggestion !== id || record.target === 'sectPr')
      : unit.kind === 'open' && unit.token !== undefined && TABLE_CONTAINERS.has(unit.token));
  return !propertyOnly || insideOne(read, id) === by;
}

/**
 * The insertion that deletion `id` joins from a unit beside one it strikes (join 2): the same
 * author's insertion of `side`. A unit `id` strikes too is part of the deletion, not an insertion
 * beside it, so a card does not change with how the struck words split into units (a fold joins
 * them), as the editor alone pairs a deletion only with an insertion that starts where it ends.
 */
export function insertionBeside(
  doc: OrderedDocument,
  id: string,
  side: OrderedItem | null | undefined
): string | null {
  if (!side || side.dels.includes(id) || !isPending(doc, id)) {
    return null;
  }

  const by = inserter(doc, side);
  return by !== null && oneMaker(doc, id, by) ? by : null;
}

const BREAK_SIDES: ReadonlySet<string> = new Set(['text', 'atom', 'mark']);

/** The units a paragraph break joins: words, objects and paragraph marks, never a move's. */
const breakSide = (item: OrderedItem | null): item is OrderedItem =>
  item !== null && item.move === null && BREAK_SIDES.has(item.kind);

/**
 * The pending deletions of a unit at its paragraph mark's depth: a struck run inside a pending
 * insertion is one revision deeper (`w:del` inside `w:ins`), where a mark's never is.
 */
const struckAtMarkDepth = (doc: OrderedDocument, unit: OrderedItem): string[] =>
  unit.kind !== 'mark' && inserter(doc, unit) !== null
    ? []
    : unit.dels.filter((id) => isPending(doc, id));

/**
 * The pairs of one person's suggestions that two units side by side join over a paragraph break
 * (join 6): a paragraph mark and the unit right before it, or the first unit of the next
 * paragraph, both inserted or both struck at one depth, in one editing moment (a minute,
 * `sameEditingMoment`, on the dates compose writes as `w:date`). Word and the
 * editor alone review them as one insertion or deletion (`mergeParagraphBreakEdits`), and a Word
 * file writes the marks, and each paragraph's struck runs, with a `w:id` of their own: so a room
 * opened from it reads one pasted paragraph or one deletion over a break as several suggestions,
 * and one person's words and their Enter, typed apart, are one review item.
 */
export function joinedOverBreak(
  doc: OrderedDocument,
  first: OrderedItem | null,
  second: OrderedItem | null
): [string, string][] {
  if (
    !breakSide(first) ||
    !breakSide(second) ||
    (first.kind !== 'mark' && second.kind !== 'mark')
  ) {
    return [];
  }

  const dateOf = (id: string) => doc.suggestions.get(id)?.attribution.date;
  const pairs: [string, string][] = [];
  const pair = (a: string | null, b: string | null) => {
    if (
      a !== null &&
      b !== null &&
      a !== b &&
      oneMaker(doc, a, b) &&
      sameEditingMoment(dateOf(a), dateOf(b))
    ) {
      pairs.push([a, b]);
    }
  };
  pair(inserter(doc, first), inserter(doc, second));
  for (const a of struckAtMarkDepth(doc, first)) {
    for (const b of struckAtMarkDepth(doc, second)) {
      pair(a, b);
    }
  }

  return pairs;
}

/**
 * The pending suggestions whose revision holds the mark `id` writes on `item` in the Word file,
 * where the engine decides the two as one (`planRevisionBatch` joins a revision to the one around
 * it, except a format or property record inside a text insertion or deletion): the insertion,
 * deletion or move of `object`, whose text box holds the item, and a move of the item itself
 * around a record on it (`w:moveFrom`, `w:moveTo`).
 */
export function holdersOf(
  read: CardRead,
  item: OrderedItem,
  id: string,
  object: OrderedItem | null
): string[] {
  const record = writesRecord(item, id);
  const text = item.by === id || item.dels.includes(id);
  const out = new Set<string>();
  const add = (holder: string | null) => {
    if (holder !== null && holder !== id && isPending(read.doc, holder)) {
      out.add(holder);
    }
  };
  if (record) {
    add(read.moverOf(item));
    add(item.move === null ? null : item.by);
  }

  if (object !== null && text) {
    add(object.by);
    for (const deleter of object.dels) {
      add(deleter);
    }
  } else if (object !== null && record) {
    add(object.move === null ? null : object.by);
    add(read.moverOf(object));
  }

  return [...out];
}

/**
 * The pending suggestions whose marks the revision of `id` on `item` holds (`holdersOf`, read
 * from the holder): records on words a move of `id` took away or put in, and the marks in the
 * text boxes of an object `id` inserted, struck or moved.
 */
export function heldIn(
  read: CardRead,
  item: OrderedItem,
  id: string,
  object: OrderedItem | null
): string[] {
  const doc = read.doc;
  const out = new Set<string>();
  for (const other of changers(doc, item)) {
    if (holdersOf(read, item, other, object).includes(id)) {
      out.add(other);
    }
  }

  if (item.by !== id && !item.dels.includes(id)) {
    return [...out];
  }

  for (const name of textBoxesOfAtom(doc, item)) {
    const story = doc.stories.get(name);
    for (const inner of story?.tree.items() ?? []) {
      if (!read.isUnit(inner, story)) {
        continue;
      }

      const marks = changers(doc, inner);
      if (isPending(doc, inner.by)) {
        marks.push(inner.by);
      }

      for (const other of marks) {
        if (holdersOf(read, inner, other, item).includes(id)) {
          out.add(other);
        }
      }
    }
  }

  return [...out];
}

function unitBefore(read: CardRead, story: OrderedStory, item: OrderedItem) {
  for (let prev = story.tree.prev(item); prev; prev = story.tree.prev(prev))
    if (read.isUnit(prev, story)) return prev;
  return null;
}

function unitAfter(read: CardRead, story: OrderedStory, item: OrderedItem) {
  for (let next = story.tree.next(item); next; next = story.tree.next(next))
    if (read.isUnit(next, story)) return next;
  return null;
}

/**
 * Whether a unit `id` inserted goes on a run of units `by` inserted (join 3): one person's
 * insertions, of one suggestion or several. Compose writes a suggestion's inserted words and its
 * inserted paragraph marks with a `w:id` each, so a reopen reads one pasted paragraph as two
 * suggestions, where the editor alone reads one insertion (`mergeParagraphBreakEdits`).
 */
export const sameRun = (doc: OrderedDocument, id: string | null, by: string): id is string =>
  id !== null && oneMaker(doc, id, by);

/** A run of units one person inserted (join 3): its last unit, and the suggestions on it. */
interface Run {
  readonly end: OrderedItem;
  readonly suggestions: ReadonlySet<string>;
}

/** The run of units `by`'s maker inserted that starts at `start`. */
function runFrom(read: CardRead, story: OrderedStory, start: OrderedItem, by: string): Run {
  const suggestions = new Set<string>();
  let end = start;
  for (let unit: OrderedItem | null = start; unit; unit = unitAfter(read, story, unit)) {
    const id = inserter(read.doc, unit);
    if (!sameRun(read.doc, id, by)) {
      break;
    }

    suggestions.add(id);
    end = unit;
  }

  return { end, suggestions };
}

/** The first unit of the run of units `by`'s maker inserted that goes on at `from`. */
function runStart(read: CardRead, story: OrderedStory, from: OrderedItem, by: string) {
  let start = from;
  for (let prev = unitBefore(read, story, start); prev; prev = unitBefore(read, story, prev)) {
    if (!sameRun(read.doc, inserter(read.doc, prev), by)) {
      break;
    }

    start = prev;
  }

  return start;
}

/** One card search: the units it visited, and how a suggestion it finds joins the card. */
interface CardSearch {
  readonly read: CardRead;
  /** The first unit of each run of one person's units that join 3 looked at. */
  readonly runs: Set<OrderedItem>;
  readonly add: (id: string) => void;
}

/** One unit of suggestion `x` that a search visits, with its inserter, changers and neighbours. */
interface UnitVisit {
  readonly story: OrderedStory;
  readonly unit: OrderedItem;
  readonly x: string;
  readonly by: string | null;
  readonly changed: readonly string[];
  readonly before: OrderedItem | null;
  readonly after: OrderedItem | null;
}

/**
 * The suggestions one unit of `x` joins `x` with. The joins, over the shown units of a story
 * (zero-width markers and hidden items are passed over), as the host's `cardsOf` rule reads them:
 *
 *  1. On one unit: a change by one author on another author's pending insertion (a table
 *     property change only when all of it is inside that insertion, `joinsInsertion`).
 *  2. On two units side by side: a deletion next to an insertion by the same author.
 *  3. Over a run of units one person inserted (`sameRun`): when the units on both sides of the
 *     run are another author's one pending insertion, the run joins it. A run that starts a row
 *     does not.
 *  4. On one unit: what an author inserted inside their own pending new row or cell, in a later
 *     change, joins that row's or cell's card (`ownContainer`), as the editor alone shows a new
 *     row and the words typed in it as one card, and as 2.x decided a row with what it holds.
 *  5. On one unit: an author's revision inside another of theirs, where the engine decides the
 *     two as one (`holdersOf`): their words in the text box of an object they inserted, struck or
 *     moved, and their record on what they moved. Another person's there is refused (`nested`).
 *  6. On two units side by side, one a paragraph mark: one person's insertions, or deletions, in
 *     one editing moment (`joinedOverBreak`), as Word and the editor alone review them as one.
 */
function joinsAt(search: CardSearch, story: OrderedStory, unit: OrderedItem, x: string): void {
  const { read, add } = search;
  const doc = read.doc;

  // 4. x's words in the same author's new row or cell, or that author's words in x's (the label
  // index lists a unit under every new container around it, so both sides visit it)
  const own = ownContainer(doc, unit);
  if (own === x && unit.by !== null) {
    add(unit.by);
  } else if (own !== null && unit.by === x) {
    add(own);
  }

  const visit: UnitVisit = {
    story,
    unit,
    x,
    by: inserter(doc, unit),
    changed: changers(doc, unit),
    before: unitBefore(read, story, unit),
    after: unitAfter(read, story, unit),
  };
  if (visit.by === x) {
    joinsAsInserter(search, visit);
  }

  if (visit.changed.includes(x)) {
    joinsAsChanger(search, visit);
  }

  // 5. x's revision and the same author's around it or inside it
  const object = read.objectOf(story);
  for (const id of [...holdersOf(read, unit, x, object), ...heldIn(read, unit, x, object)]) {
    if (oneMaker(doc, id, x)) {
      add(id);
    }
  }

  // 6. x's insertion or deletion and the same person's over a paragraph break
  const overBreak = [
    ...joinedOverBreak(doc, visit.before, unit),
    ...joinedOverBreak(doc, unit, visit.after),
  ];
  for (const [a, b] of overBreak) {
    if (a === x) {
      add(b);
    } else if (b === x) {
      add(a);
    }
  }
}

/** Joins 1 to 3 of a unit that `x` inserted. */
function joinsAsInserter(search: CardSearch, visit: UnitVisit): void {
  const { read, add, runs } = search;
  const doc = read.doc;
  const { story, unit, x, after } = visit;

  // 1. Another author's change on x's insertion
  for (const id of visit.changed) {
    if (!oneMaker(doc, id, x) && joinsInsertion(read, unit, id, x)) {
      add(id);
    }
  }

  // 2. The same author's deletion right before or after x's insertion
  for (const side of [visit.before, after]) {
    for (const id of side?.dels ?? []) {
      if (insertionBeside(doc, id, unit) !== null) {
        add(id);
      }
    }
  }

  // 3. x's run inside another author's insertion
  const start = runStart(read, story, unit, x);
  if (!runs.has(start) && !startsRow(start)) {
    runs.add(start);
    const run = runFrom(read, story, start, x);
    const outerItem = unitBefore(read, story, start);
    const afterItem = unitAfter(read, story, run.end);
    const outer = outerItem ? inserter(doc, outerItem) : null;
    if (
      outer !== null &&
      afterItem &&
      inserter(doc, afterItem) === outer &&
      !oneMaker(doc, outer, x)
    ) {
      add(outer);
      for (const id of run.suggestions) {
        add(id);
      }
    }
  }

  // 3. Another author's run inside x's insertion, starting right after this unit
  const next = after ? inserter(doc, after) : null;
  if (after && next !== null && next !== x && !oneMaker(doc, next, x) && !startsRow(after)) {
    const run = runFrom(read, story, after, next);
    const close = unitAfter(read, story, run.end);
    if (close && inserter(doc, close) === x) {
      for (const id of run.suggestions) {
        add(id);
      }
    }
  }
}

/** Joins 1 and 2 of a unit that `x` changes without inserting it. */
function joinsAsChanger(search: CardSearch, visit: UnitVisit): void {
  const { read, add } = search;
  const doc = read.doc;
  const { unit, x, by } = visit;

  // 1. x's change on another author's insertion
  if (by !== null && !oneMaker(doc, by, x) && joinsInsertion(read, unit, x, by)) {
    add(by);
  }

  // 2. x's deletion right before or after the same author's insertion
  if (!unit.dels.includes(x)) {
    return;
  }

  for (const side of [visit.before, visit.after]) {
    const sideBy = insertionBeside(doc, x, side);
    if (sideBy !== null) {
      add(sideBy);
    }
  }
}

/** A card of these suggestions, by creation order: the first one's id and author. */
export function cardFrom(doc: OrderedDocument, ids: readonly string[]): OrderedCard | null {
  const seqOf = (id: string) => doc.suggestions.get(id)?.seq ?? 0;
  const sorted = [...ids].sort((a, b) => seqOf(a) - seqOf(b));
  const first = sorted[0];
  if (first === undefined) {
    return null;
  }

  return { id: first, suggestions: sorted, author: authorOf(doc, first) };
}

/**
 * The review card that holds a pending suggestion: the one `orderedCards` gives, or the
 * suggestion alone when it shows nowhere. Null when the suggestion is not pending, or when it is
 * only in a note whose references show nowhere or in a text box whose object went, which
 * `orderedCards` leaves off every card too. The search visits the card's own items and the units
 * around them only (and, for a note, which notes show).
 *
 * @public
 */
export function orderedCardOf(doc: OrderedDocument, suggestion: string): OrderedCard | null {
  const read = new CardRead(doc);
  if (!isPending(doc, suggestion) || read.onlyLeftOut(suggestion)) {
    return null;
  }

  const members = new Set([suggestion]);
  const queue = [suggestion];
  const search: CardSearch = {
    read,
    runs: new Set(),
    add: (id) => {
      if (members.has(id)) {
        return;
      }

      members.add(id);
      queue.push(id);
    },
  };
  for (let x = queue.pop(); x !== undefined; x = queue.pop()) {
    for (const item of doc.labelled.get(x) ?? []) {
      if (!isCardUnit(doc, item)) {
        continue;
      }

      const story = storyOfItem(doc, item);
      if (story && !read.isLeftOut(item, story)) {
        joinsAt(search, story, item, x);
      }
    }
  }

  return cardFrom(doc, [...members]);
}
