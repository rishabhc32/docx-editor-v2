// Moves and copies: edits whose items land in two places at once.

import type { OrderedViewChar, OrderedViewParagraph } from '../compose/context.ts';
import { currentObjectNode } from '../compose/text-boxes.ts';
import { isPending, suggestionsOf } from '../model/document.ts';
import { insertItems, isolateUnits, relabel } from '../model/mutations.ts';
import { OrderedRefusal } from '../model/refusal.ts';
import { textBoxesShow } from '../model/text-boxes.ts';
import { currentFace, suggestionFor, withNewIds, type Ctx } from './context.ts';
import { moveRangeItems } from './marker.ts';
import { refuseLocked } from '../locked-content.ts';
import { groupBySpace, insertText, type Piece } from './text.ts';

/** Refuse words a move or a copy cannot carry: a prompt, a field, or an object outside a run. */
function refuseUncopyable(chars: readonly OrderedViewChar[]): void {
  if (chars.some((c) => c.item.prompt === true)) {
    throw new OrderedRefusal('move-of-prompt');
  }

  if (chars.some((c) => c.item.kind === 'atom' && (!c.item.node || c.item.pieces || c.item.bare))) {
    throw new OrderedRefusal('move-of-container', 'a field or an object outside a run');
  }
}

/**
 * Whether a suggestion holds a word, so a move cannot carry it: one inserted or struck it, a
 * pending format record is on it, or a pending suggestion shows in its text box. The copy takes
 * the word's face as it shows, with no record, so the format would stay on the copy past its
 * reject; and a new object's text box reads each revision in it as the move's, so another
 * person's change would go into the move under the mover's name.
 */
function heldBySuggestion(ctx: Ctx, c: OrderedViewChar): boolean {
  return (
    c.item.by !== null ||
    c.deleted ||
    c.item.fmts.some((record) => isPending(ctx.doc, record.suggestion)) ||
    textBoxesShow(ctx.doc, c.item, (item) =>
      [...suggestionsOf(item)].some((id) => isPending(ctx.doc, id))
    )
  );
}

/**
 * The pieces that type a copy of view characters: one for each run of characters of one item,
 * in its face as it shows now; an object gets a node of its own.
 */
function piecesOf(ctx: Ctx, chars: readonly OrderedViewChar[]): Piece[] {
  const pieces: Piece[] = [];
  for (let k = 0; k < chars.length; ) {
    const item = chars[k]?.item;
    if (!item) {
      break;
    }

    let n = k;
    while (n < chars.length && chars[n]?.item === item) {
      n += 1;
    }

    const face = currentFace(ctx, item);

    // An object with a text box takes the text box as it shows now
    const node = currentObjectNode(ctx.doc, ctx.story, item);
    if (item.kind === 'atom' && node && node.kind !== 'textValue') {
      for (let a = k; a < n; a += 1) {
        pieces.push({ text: item.text, face, content: withNewIds(ctx, node) });
      }
    } else {
      const text = chars
        .slice(k, n)
        .map((c) => c.ch)
        .join('');
      pieces.push({ text, face });
    }

    k = n;
  }

  return pieces;
}

/**
 * Move words: the source struck as moved-from text, a copy at the destination as moved-to
 * text, in one suggestion (Word records a move this way; the engine has no gesture). The source
 * is base text in one paragraph; the copy takes the source's face, and objects get nodes of
 * their own.
 */
export function moveText(
  ctx: Ctx,
  from: OrderedViewParagraph,
  start: number,
  end: number,
  to: OrderedViewParagraph,
  offset: number
): string {
  refuseLocked(ctx, from, start, end);
  refuseLocked(ctx, to, offset, offset);
  const chars = from.chars.slice(start, end);
  if (chars.length === 0) throw new OrderedRefusal('empty-range', 'a move of nothing');
  if (chars.some((c) => heldBySuggestion(ctx, c))) {
    throw new OrderedRefusal('move-of-suggestion', 'words another suggestion holds');
  }

  refuseUncopyable(chars);
  if (to.id === from.id && offset > start && offset < end)
    throw new OrderedRefusal('move-into-itself');
  const suggestion = suggestionFor(ctx);
  const name = ctx.ids.move();
  const pieces = piecesOf(ctx, chars);

  // The destination first: striking the source leaves every view offset where it is
  insertText({ ...ctx, join: suggestion.id }, to, offset, '', {
    pieces,
    move: name,
    outsideOf: '',
  });
  const struck = groupBySpace(chars).flatMap((group) =>
    isolateUnits(ctx.doc, ctx.story, group.space, group.start, group.end)
  );
  for (const item of struck) {
    relabel(ctx.doc, ctx.story, item, { dels: [...item.dels, suggestion.id], move: name });
  }

  // The struck source between its range markers, as the copy is
  const first = struck[0];
  const last = struck[struck.length - 1];
  if (first && last) {
    const [start, end] = moveRangeItems(ctx, from, 'From', name, suggestion.id);
    insertItems(ctx.doc, ctx.story, ctx.story.tree.prev(first), [start]);
    insertItems(ctx.doc, ctx.story, last, [end]);
  }

  return suggestion.id;
}

// ---- copies ----

/**
 * Copy words and objects of one paragraph to another place, as an insertion that keeps their
 * faces: a paste of the document's own content. An object's copy keeps its drawing id, as the
 * engine's paste of a picture keeps it.
 */
export function copyText(
  ctx: Ctx,
  from: OrderedViewParagraph,
  start: number,
  end: number,
  to: OrderedViewParagraph,
  offset: number
): string {
  refuseLocked(ctx, from, start, end);
  refuseLocked(ctx, to, offset, offset);
  const chars = from.chars.slice(start, end);
  if (chars.length === 0) throw new OrderedRefusal('empty-range', 'a copy of nothing');
  refuseUncopyable(chars);
  const pieces = piecesOf(ctx, chars);
  return insertText(ctx, to, offset, '', { pieces });
}
