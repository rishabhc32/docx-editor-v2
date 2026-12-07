// Enter inside a link or a control splits it in two parts (`splitContainers`), and taking the
// Enter back leaves one container again (`isSplitEdge`). Not when something that still shows
// lies between the parts, such as another person's new link or words typed at the first part's
// end: one container around it would nest it or take it in, which the engine never writes.

import { isHidden, isSplitEdge, storyOfItem } from '../model/document.ts';
import { relabel } from '../model/mutations.ts';
import type { OrderedDocument, OrderedItem, OrderedStory } from '../model/types.ts';

interface SplitPair {
  readonly story: OrderedStory;
  readonly close: OrderedItem;
  readonly open: OrderedItem;
}

/**
 * Keep the two parts of each container that `edges` split (the edges a take-back of their Enter
 * just hid) when something that still shows lies between them: they stay two containers of the
 * file, as a decision on the Enter leaves them and the engine's reject does.
 */
export function keepSplitPartsApart(doc: OrderedDocument, edges: readonly OrderedItem[]): void {
  const pairs = splitPairs(doc, edges);

  // A kept pair shows between the parts of a container around it, so look again after each
  let kept = pairs.find((pair) => holdsShown(doc, pair));
  while (kept) {
    for (const edge of [kept.close, kept.open]) {
      relabel(doc, kept.story, edge, { by: null, retracted: false, taken: null });
    }

    pairs.splice(pairs.indexOf(kept), 1);
    kept = pairs.find((pair) => holdsShown(doc, pair));
  }
}

/** Each close edge among `edges` with the open edge among them that starts its container's rest. */
function splitPairs(doc: OrderedDocument, edges: readonly OrderedItem[]): SplitPair[] {
  const given = new Set(edges);
  const pairs: SplitPair[] = [];
  for (const close of edges) {
    const story = close.kind === 'close' && isSplitEdge(close) ? storyOfItem(doc, close) : null;
    if (!story) {
      continue;
    }

    for (let at = story.tree.next(close); at; at = story.tree.next(at)) {
      if (at.kind === 'open' && at.pair === close.pair && given.has(at)) {
        pairs.push({ story, close, open: at });
        break;
      }
    }
  }

  return pairs;
}

/** Whether anything between the two parts still shows. */
function holdsShown(doc: OrderedDocument, { story, close, open }: SplitPair): boolean {
  for (let at = story.tree.next(close); at && at !== open; at = story.tree.next(at)) {
    if (!isHidden(doc, at)) {
      return true;
    }
  }

  return false;
}
