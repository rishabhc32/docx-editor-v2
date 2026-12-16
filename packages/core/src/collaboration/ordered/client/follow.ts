// A session that follows its room to the room's next file (design D14). A close keeps the room's
// base and the addresses of its file, so this person's changes the room did not order apply to the
// next file as they are. The file's `lastCounters` hold the highest counter the room ordered of
// each namespace, and the session sends its changes and its decisions in the order of their
// counters, so a change at or under its namespace's counter is one the room answered before the
// close: the file holds it, or the room refused it.

import { orderedMadeBeforeFile } from '../change/before-file.ts';
import { parseOrderedChangeId } from '../change/ids.ts';
import type { OrderedStampedChange } from '../change/types.ts';
import { wordBaseOf } from '../model/checkpoint.ts';
import { defaultParagraphStyle } from './identity.ts';
import type { OrderedWordFile } from './open.ts';
import type { OrderedClientRefusalReport } from './refusal.ts';
import {
  OrderedReplica,
  type OrderedCarriedChange,
  type OrderedReplicaOptions,
} from './replica.ts';
import type { OrderedSessionCore } from './session.ts';

/** A change the session did not apply again on the room's next file, and why. @public */
export interface OrderedFollowDropped {
  /** The change's id. */
  readonly id: string;
  /**
   * Why: `other-file` for a change that undoes one made before the file, or for every change
   * when the file holds another Word file; `decision-in-flight` for a decision the room had not
   * answered when the session learned of the close (the room may still have decided it, when
   * the connection dropped before the close); else the refusal of its apply on the next file,
   * such as `unknown-address` for a place the close removed.
   */
  readonly reason: string;
}

/**
 * What a session did with this person's changes when it followed its room to the room's next
 * file. Every change the room had not ordered, as far as the session knew, is in one list.
 *
 * @public
 */
export interface OrderedFileFollowed {
  /** The room's file number the session follows now. */
  readonly file: number;
  /**
   * Changes the room answered before its close, which the session does not send again: the next
   * file holds each one the room ordered. Only after a connection dropped before the close.
   */
  readonly answered: readonly string[];
  /** Changes applied again on the next file, which the session sends. */
  readonly kept: readonly string[];
  /** Changes not applied again, and why. */
  readonly dropped: readonly OrderedFollowDropped[];
}

/** What the next file takes of the carried changes, before any of them applies there. */
export interface OrderedFollowPlan {
  /** The changes to queue on the next file, in order. */
  readonly adopt: readonly OrderedCarriedChange[];
  readonly answered: readonly string[];
  readonly dropped: readonly OrderedFollowDropped[];
}

/**
 * Which carried changes the next file takes, in order. A change at or under its namespace's
 * counter in `counters` (the next file's) was answered by the room: it is not sent again, and a
 * change the copy saw ordered is not reported. A change that undoes one made before the file
 * goes, as the room refuses it (`other-file`). Every other change applies again as it is.
 */
function planFollow(
  carried: readonly OrderedCarriedChange[],
  counters: ReadonlyMap<string, number>
): OrderedFollowPlan {
  const adopt: OrderedCarriedChange[] = [];
  const answered: string[] = [];
  const dropped: OrderedFollowDropped[] = [];
  for (const entry of carried) {
    const { change } = entry;
    const parsed = parseOrderedChangeId(change.id);
    const saved = parsed === null ? undefined : counters.get(parsed.namespace);
    if (parsed !== null && saved !== undefined && parsed.counter <= saved) {
      if (!entry.ordered) {
        answered.push(change.id);
      }

      continue;
    }

    if (orderedMadeBeforeFile(change, counters) !== null) {
      dropped.push({ id: change.id, reason: 'other-file' });
      continue;
    }

    adopt.push(entry);
  }

  return { adopt, answered, dropped };
}

/** A follow until the copy caught up with the next file. */
export interface OrderedFollowing {
  readonly file: number;
  readonly plan: OrderedFollowPlan;
  /** Adopted changes the next file refused, by id, with the reason. */
  readonly refused: Map<string, string>;
  /** Decisions the room had not answered. */
  readonly decisions: readonly string[];
}

/** The reason a refusal of a carried change gives in the follow's result. */
export function followReason(report: OrderedClientRefusalReport): string {
  return (report.reason === 'pending-refused' ? report.detail : undefined) ?? report.reason;
}

/** What a follow did, once the copy caught up: an adopted change the next file refused is dropped. */
export function followResult(following: OrderedFollowing): OrderedFileFollowed {
  const { plan, refused } = following;
  const kept: string[] = [];
  const dropped = [...plan.dropped];
  for (const { change } of plan.adopt) {
    const reason = refused.get(change.id);
    if (reason === undefined) {
      kept.push(change.id);
    } else {
      dropped.push({ id: change.id, reason });
    }
  }

  for (const id of following.decisions) {
    dropped.push({ id, reason: 'decision-in-flight' });
  }

  return { file: following.file, answered: plan.answered, kept, dropped };
}

/** The copy of the room's next file a session follows to, and what it took of the carried changes. */
export interface OrderedNextCopy {
  readonly core: OrderedSessionCore;
  readonly plan: OrderedFollowPlan;
  /** The adopted changes that did not apply on the next file, by id, with the reason. */
  readonly refused: Map<string, string>;
}

/**
 * The copy of the room's next file, opened, with the room's changes after it (`changes`, as
 * `welcome` gives their first part) and then the changes `replaced` carries over. The replica
 * counts on past the counters `replaced` gave. A file loaded from another Word file (another
 * load number or base) takes none of them: no address of the old one resolves there.
 *
 * @throws OrderedReplicaDiverged when one of the room's changes does not apply on the file.
 */
export function nextCopy(
  replaced: OrderedSessionCore,
  opened: OrderedWordFile,
  settings: Omit<OrderedReplicaOptions, 'doc' | 'counter'>,
  changes: readonly OrderedStampedChange[]
): OrderedNextCopy {
  const doc = opened.document;

  // What the room's file holds, before its changes: the room refuses by these counters
  const counters = new Map(doc.lastCounters);
  const replica = new OrderedReplica({ ...settings, doc, counter: replaced.replica.counter });
  replica.receive(changes);
  const carried = replaced.replica.carried();
  const sameLoad =
    doc.file === replaced.replica.doc.file &&
    opened.wordBase.sha256 === wordBaseOf(replaced.base).sha256;
  const plan = sameLoad
    ? planFollow(carried, counters)
    : {
        adopt: [],
        answered: [],
        dropped: carried.map(({ change }) => ({ id: change.id, reason: 'other-file' })),
      };
  const refused = new Map<string, string>();
  for (const report of replica.adopt(plan.adopt).refused) {
    if (report.change !== undefined) {
      refused.set(report.change, followReason(report));
    }
  }

  const core = {
    replica,
    base: opened.base,
    defaultParagraphStyle: defaultParagraphStyle(opened.base),
  };
  return { core, plan, refused };
}
