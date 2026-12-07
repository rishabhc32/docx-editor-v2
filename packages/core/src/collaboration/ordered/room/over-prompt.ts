// A party's edit that puts content in a control in place of its shown prompt, while another
// person's pending suggestion is on that prompt, or another person's comment starts or ends
// inside it.
//
// Content in a control replaces its prompt: Word drops the prompt's runs, and the engine empties
// them (`clearPlaceholder`), with any revision on them. The save keeps the prompt's words only,
// so another person's pending suggestion on the prompt would not survive a save, and the room's
// rule finds it gone. A comment's markers stay beside the content, so a reject would leave that
// comment covering other words. The suggestions-only policy refuses such an edit as `nested`.

import { ComposeContext } from '../compose/context.ts';
import {
  ownItems,
  promptControlsAround,
  replacedPromptOf,
  showsPrompt,
} from '../compose/paragraph.ts';
import { commentMarkerOf } from '../model/comments.ts';
import { isHidden, isPending, pendingByOther } from '../model/document.ts';
import { sameMaker, type OrderedMaker } from '../model/person.ts';
import {
  isUnit,
  type OrderedDocument,
  type OrderedItem,
  type OrderedStory,
} from '../model/types.ts';
import type { OrderedCaret, OrderedTouched } from '../change/targets.ts';
import type { OrderedEditChange } from '../change/types.ts';
import { itemsInside } from '../placement.ts';

/** Where a caret is against a shown prompt. */
type PromptPlace = 'edge' | 'inside' | 'block-edge' | 'block';

/** Kinds that fill the control they name, in place of its prompt. */
const FILLS: ReadonlySet<OrderedEditChange['kind']> = new Set(['control-value', 'building-block']);

/** Kinds whose content is typed text. */
const TYPED: ReadonlySet<OrderedEditChange['kind']> = new Set(['insert', 'move', 'insert-note']);

/**
 * Whether the change's content is typed text, which goes in through a prompt's edge too
 * (placement rule 7, `promptSite`): words, a move's words, a note's reference, a paste of one
 * paragraph.
 */
function isTyped(change: OrderedEditChange): boolean {
  if (change.kind === 'insert-fragment') {
    return change.blocks.length === 1 && change.blocks[0]?.e === 'w:p' && change.whole !== true;
  }

  return TYPED.has(change.kind);
}

/**
 * The unit next to a caret in its paragraph, as a view reads it: past container edges, markers
 * with no width and hidden items; null at a paragraph mark.
 */
function unitBeside(
  doc: OrderedDocument,
  story: OrderedStory,
  from: OrderedItem | null,
  step: 'prev' | 'next'
): OrderedItem | null {
  for (let item = from; item !== null; item = story.tree[step](item)) {
    if (item.kind === 'mark') return null;
    if (isUnit(item) && !isHidden(doc, item)) return item;
  }

  return null;
}

/**
 * The control whose shown prompt a caret is at, and where, as the edit places `typed` content
 * or other content there.
 */
function promptAt(
  ctx: ComposeContext,
  story: OrderedStory,
  caret: OrderedCaret,
  typed: boolean
): { readonly control: OrderedItem; readonly place: PromptPlace } | null {
  // Inside an item, both are that item (`before` is `at` then)
  const before = unitBeside(ctx.doc, story, caret.before, 'prev');
  const after = unitBeside(ctx.doc, story, caret.at, 'next');
  let control: OrderedItem | null;
  let both: boolean;
  if (typed) {
    // Typed text replaces the outermost shown prompt, at the unit after the caret first
    // (`promptSite`)
    const next = after ? replacedPromptOf(ctx, after) : null;
    const previous = before ? replacedPromptOf(ctx, before) : null;
    control = next ?? previous;
    both = next === previous;
  } else {
    // Other content goes in the innermost control that holds both sides, and at a control's
    // edge beside it (`siteAt`)
    const previous = before ? [...promptControlsAround(story, before)] : [];
    const next = after ? [...promptControlsAround(story, after)] : [];
    const common = next.find((open) => previous.includes(open));
    const near = common ?? next[0] ?? previous[0];
    control = near && showsPrompt(ctx, near) ? near : null;
    both = common !== undefined;
  }

  if (!control) {
    return null;
  }

  if (control.token === 'sdtBlock') return { control, place: both ? 'block' : 'block-edge' };
  return { control, place: both ? 'inside' : 'edge' };
}

/**
 * Whether a caret is at a shown prompt: there the edits place their items by the prompt's rules,
 * not at the caret (`promptSite`, `promptBreakSite`), so the room judges where they land once
 * applied.
 */
export function atShownPrompt(
  doc: OrderedDocument,
  story: OrderedStory,
  caret: OrderedCaret
): boolean {
  return promptAt(new ComposeContext(doc, story, {}), story, caret, true) !== null;
}

/**
 * Whether the change puts content in the control at a caret there, as the edits place it (the
 * room policy test checks each kind at each place against the save):
 *  - a control value or a building block fills the control;
 *  - at a caret strictly inside an inline prompt, or in a block prompt's paragraph, every new
 *    item goes in the control; not a table (it goes beside the paragraph), and not Enter, which
 *    the engine refuses inside an inline prompt. Enter removes a block prompt anywhere in its
 *    paragraph, its edges too, as Word's Return replaces the selected prompt (policy 4);
 *  - at an inline prompt's edge only typed text goes in (`isTyped`). An object, a tab, a break
 *    or a table goes beside the control.
 */
function fillsAt(change: OrderedEditChange, place: PromptPlace): boolean {
  if (change.kind === 'insert-table') return false;
  if (change.kind === 'split') return place === 'block' || place === 'block-edge';
  return place !== 'edge' || isTyped(change);
}

/** Whether an item is the start or the end of a comment's range by someone other than `maker`. */
function othersRangeMarker(doc: OrderedDocument, maker: OrderedMaker, item: OrderedItem): boolean {
  const found = commentMarkerOf(item.node);
  const comment = found === null ? undefined : doc.comments.get(found.id);
  return (
    found?.marker !== 'reference' &&
    comment !== undefined &&
    !sameMaker({ author: comment.author, person: comment.person }, maker)
  );
}

/**
 * Whether a pending suggestion of someone other than `maker` is on a control's prompt, or
 * another person's comment starts or ends between two of its units. Content in the prompt's
 * place keeps the comment's markers at its edge (`valueContent`), so the prompt shown again
 * after a reject would leave that comment covering other words.
 */
function othersOnPrompt(
  doc: OrderedDocument,
  maker: OrderedMaker,
  story: OrderedStory,
  control: OrderedItem
): boolean {
  const others = (id: string | null) => pendingByOther(doc, id, maker);
  let unitBefore = false;
  let markerAfterUnit = false;
  for (const item of ownItems(itemsInside(story, control), control)) {
    if (unitBefore && othersRangeMarker(doc, maker, item)) {
      markerAfterUnit = true;
    }

    // A unit gone for good shows nowhere, and the save drops it with its records
    if (item.prompt !== true || item.gone) continue;
    if (others(item.by) || item.dels.some(others)) return true;
    if (item.fmts.some((f) => others(f.suggestion))) return true;
    if (item.props.some((p) => others(p.suggestion))) return true;
    if (isUnit(item)) {
      if (markerAfterUnit) return true;
      unitBefore = true;
    }
  }

  return false;
}

/** The controls whose shown prompt the edit fills with content, as the edits place it. */
function filledPrompts(
  doc: OrderedDocument,
  change: OrderedEditChange,
  touched: OrderedTouched
): OrderedItem[] {
  const story = touched.story;
  if (story === null) {
    return [];
  }

  const ctx = new ComposeContext(doc, story, {});
  const out: OrderedItem[] = [];
  if (FILLS.has(change.kind)) {
    for (const item of touched.items) {
      if (item.kind === 'open' && item.prompt === true && showsPrompt(ctx, item)) {
        out.push(item);
      }
    }
  }

  const typed = isTyped(change);
  for (const caret of touched.carets) {
    let found = promptAt(ctx, story, caret, typed);

    // Paragraphs pasted inside an inline control land there as one line (`insideBlocks`)
    if (!typed && change.kind === 'insert-fragment' && found?.place === 'inside') {
      found = promptAt(ctx, story, caret, true);
    }

    if (found && fillsAt(change, found.place)) {
      out.push(found.control);
    }
  }

  return out;
}

/**
 * Whether a party's edit puts content in a control in place of its shown prompt while another
 * person's pending suggestion or comment marker is in that prompt (`othersOnPrompt`): the save
 * would lose that suggestion, or a reject would move that comment.
 */
export function fillsOthersPrompt(
  doc: OrderedDocument,
  maker: OrderedMaker,
  change: OrderedEditChange,
  touched: OrderedTouched
): boolean {
  const story = touched.story;
  return (
    story !== null &&
    filledPrompts(doc, change, touched).some((control) =>
      othersOnPrompt(doc, maker, story, control)
    )
  );
}

/**
 * Whether an edit, by anyone, puts content in a control in place of its shown prompt while a
 * unit of that prompt is part of a pending move. The glossary that keeps the prompt is a
 * document of its own (ECMA-376 Part 1, 17.12), and a move's halves pair by their range's name
 * in one document (17.13.5.21 to 17.13.5.24), so the prompt cannot take that half with it: the
 * engine refuses the edit (`replacedContentOf`), and deciding the move first lets it in.
 */
export function fillsMovedPrompt(
  doc: OrderedDocument,
  change: OrderedEditChange,
  touched: OrderedTouched
): boolean {
  const story = touched.story;
  if (story === null) {
    return false;
  }

  const pending = (id: string | null) => isPending(doc, id);
  for (const control of filledPrompts(doc, change, touched)) {
    for (const item of ownItems(itemsInside(story, control), control)) {
      if (
        item.prompt === true &&
        item.move !== null &&
        (pending(item.by) || item.dels.some(pending))
      ) {
        return true;
      }
    }
  }

  return false;
}
