// What a host gives an ordered client, and the session and handle it gets back (design D7).

import type {
  CollaborationEditorPosition,
  CollaborationIdentity,
  EditorCollaborationSession,
} from '../../index.ts';
import type { OoxmlPackageLimits } from '../../../store/package/ooxml-package.ts';
import type { OrderedChange } from '../change/types.ts';
import type { OrderedPerson } from '../model/person.ts';
import type { OrderedDocument } from '../model/types.ts';
import type { OrderedEventMessage, OrderedReloadReason } from '../protocol/messages.ts';
import type { OrderedFileFollowed } from './follow.ts';
import type { OrderedSchedule } from './link.ts';
import type { OrderedMediaReader } from './media-reads.ts';
import type { OrderedMediaUploader } from './media-uploads.ts';
import type { OrderedClientRefusalReport } from './refusal.ts';
import type { OrderedTransport } from './transport.ts';

/** How a host creates an ordered client. @public */
export interface OrderedCollaborationOptions {
  readonly transport: OrderedTransport;
  /** The room's name, as the room server knows it. */
  readonly room: string;
  /**
   * The engine's code version, the same string the room server runs (for example the
   * `@docx-editor.dev/core` package version): copies apply changes alike only on one code.
   */
  readonly code: string;
  readonly identity: CollaborationIdentity;
  /**
   * The person the room stamps for this login, as the host's login gives it: the local copy
   * stamps it until the room's stamp replaces it. Default: the identity's actor id and name, with
   * no company.
   */
  readonly person?: OrderedPerson;
  /** The editor port's document id. Default: the room's name. */
  readonly documentId?: string;
  readonly sessionId?: string;
  /**
   * The namespace of this session's change ids. Default: a new one. A host may keep one for a page
   * across its reloads: the session counts on past the counters its document holds. Never give
   * one namespace to two sessions at once.
   */
  readonly namespace?: string;
  /**
   * Read the room's file `file` from `location`, the place `welcome` names: a room checkpoint
   * (`writeOrderedCheckpoint`, never a Word file), whose media the client reads through `media`.
   */
  readonly roomFile: (location: string, file: number) => Promise<Uint8Array>;
  /**
   * Read the room's base a room checkpoint names, by its SHA-256 (`orderedCheckpointBase`): the
   * Word file the room was first opened from, without the media the room's storage holds
   * (`OrderedWordFile.wordBase`). It never changes, so a host may serve it to be cached. The bytes
   * are checked against the hash and the size.
   */
  readonly wordBase: (sha256: string) => Promise<Uint8Array>;
  /**
   * Read a picture the room stores, by its SHA-256, from `location` (the place `welcome` names
   * for media). The bytes are checked against the hash and the content type before they show.
   * Without it, other people's new pictures show no image.
   */
  readonly media?: OrderedMediaReader;
  /**
   * Store a picture the room does not hold yet, at the place `welcome` names for media. A change
   * that names the picture waits until it is stored; one the storage refuses is taken back by
   * name (`blob-refused`).
   */
  readonly upload: OrderedMediaUploader;
  /** Caps on reading the room's base. */
  readonly limits?: OoxmlPackageLimits;
  /** Keep edits while the connection is down and send them on reconnect. Default true. */
  readonly offlineEditing?: boolean;
  /** A local edit, a pending change or an undo was refused. */
  readonly onRefused?: (report: OrderedClientRefusalReport) => void;
  /**
   * Called when a pending change throws something other than `OrderedRefusal` (a defect) as the
   * client applies it again. The change was taken back and refused with `apply-failed`; the host
   * logs the error here.
   */
  readonly onApplyError?: (error: unknown, change: OrderedChange) => void;
  /**
   * This person only suggests (a party in a room with the suggestions-only policy). The client
   * then refuses, before it sends, a section break that gives the next section another type, as
   * the room refuses it (`policy-direct`, reason `package`). The room still checks every change.
   * Default false.
   */
  readonly suggests?: boolean;
  /**
   * The room said to load again (`version`, `protocol` or `closed`): the session stopped, and
   * `unsent` are this person's changes the room has not ordered. A room that moved to its next
   * file (`file`), was taken by another server process (`writer`) or dropped a slow page (`slow`)
   * is joined again by the session itself.
   */
  readonly onReload?: (reason: OrderedReloadReason, unsent: readonly OrderedChange[]) => void;
  /**
   * The session followed the room to its next file (design D14): it opened the file, applied
   * this person's changes the room had not ordered again, and says here what it did with each,
   * once for each file, before the session is ready again and sends them.
   */
  readonly onFileFollowed?: (result: OrderedFileFollowed) => void;
  /**
   * An event of the room's host, passed on unread (the contract service's broadcasts: a new
   * discussion, a freeze, a new version). The document does not change.
   */
  readonly onEvent?: (event: OrderedEventMessage['event']) => void;
  /** The clock for a change's date until the room stamps it. Default: the host's `Date.now`. */
  readonly now?: () => number;
  /** Timers for reconnects and the join timeout. Default: the host's; null: none. */
  readonly schedule?: OrderedSchedule | null;
  /** Waits before each reconnect, in milliseconds. */
  readonly reconnectDelays?: readonly number[];
  /** Give up the first join after this long. Default 30 000 ms. */
  readonly joinTimeoutMs?: number;
}

/**
 * The editor's collaboration session over an ordered room, and what a host adds.
 *
 * @public
 */
export interface OrderedCollaborationSession extends EditorCollaborationSession {
  /** The namespace of this session's change ids. */
  readonly namespace: string;
  /** The last order number this copy applied. */
  order(): number;
  /** The list this copy holds. Read it; write it only through the session. */
  orderedDocument(): OrderedDocument;
  /** This person's changes the room has not ordered, also after a `reload`. */
  unsentChanges(): readonly OrderedChange[];
  /**
   * The ids of this person's decision requests the session still holds: each waits for earlier
   * changes, such as a picture's upload, and goes to the room after them. A request leaves the
   * list when it goes, so a host can time the room's answer from then.
   */
  unsentDecisions(): readonly string[];
  /** The last refusal the session reported. */
  lastRefusal(): OrderedClientRefusalReport | null;
  /**
   * Ask the room to decide the card that holds `suggestion`, as this copy shows it (an
   * organiser's decision), as `requestDecisions` does. Returns the request's change id, or null
   * without a card or a connection the room welcomed. A card that changed since is refused with
   * `stale-decision` through `onRefused`.
   */
  requestDecision(suggestion: string, status: 'accepted' | 'rejected'): string | null;
  /**
   * Ask the room to decide, in one change, the cards that hold `suggestions`, each as this copy
   * shows it (an organiser's Accept All, Reject All, or any choice of several cards). The room
   * decides each card on its own: a card that changed since stays as it is and the others are
   * decided. The change is refused with `stale-decision` through `onRefused` only when no card
   * is as this copy showed it. Returns the request's change id, or null without a card or a
   * connection the room welcomed. The request goes after this person's earlier changes: one that
   * waits for its picture's upload holds it back, and the room orders them first. After the
   * room's answer, a card whose suggestions are still pending on this copy is one the room left
   * because it changed.
   *
   * @throws Error (an `ordered-refused` refusal, reason `invalid-change`) for a request the room
   * would not read, for example more than `ORDERED_CHANGE_LIMITS.decisions` suggestions in all.
   */
  requestDecisions(suggestions: readonly string[], status: 'accepted' | 'rejected'): string | null;
  /**
   * Add a comment thread of `text` on a range of this editor (from `from` up to `to`; a caret
   * when they are one place). `text` is plain text, one paragraph for each line (`\n`), of 1 to
   * `ORDERED_CHANGE_LIMITS.comment` UTF-16 units. The copy shows it at once and sends it in the
   * next batch; the room stamps the person, whom `orderedDocument().comments.get(id).person`
   * reads. A refusal takes it back and reports through `onRefused`. Comments never enter the
   * undo history. Returns the comment's id, or null when the session takes no edit now, the
   * places are not in one story of the copy, or the copy refuses it.
   */
  addComment(
    text: string,
    from: CollaborationEditorPosition,
    to: CollaborationEditorPosition
  ): string | null;
  /**
   * Add a comment thread of `text` on the selection this session's editor holds (the range it
   * last published, which a host keeps with the editor's `retainSelection` while the person
   * writes), as `addComment` does. The session reads the selection as places of its copy, as it
   * reads the caret for typing, so the host maps no paragraphs itself. Null for a caret, a
   * selection over two stories or in a paragraph the copy does not hold yet.
   */
  addSelectionComment(text: string): string | null;
  /**
   * Reply with `text` to the thread of comment `comment` (its `w:id`), as `addComment` does: the
   * reply answers the thread's first comment, and its range sits on that comment's, after the
   * thread's earlier replies. Returns the reply's id, or null.
   */
  replyToComment(comment: string, text: string): string | null;
  /**
   * Resolve the thread of comment `comment` (its `w:id`), as `addComment` does: `note`, when
   * given, is added as this person's last reply, then every comment of the thread is resolved.
   * The room lets only an organiser resolve. Returns whether the copy took it.
   */
  resolveComment(comment: string, note?: string): boolean;
  /** Connect again now. */
  reconnect(): void;
}

/** A created client: the document for the editor, and the session. @public */
export interface OrderedCollaborationHandle {
  /** The room's document as `.docx` bytes, for the editor to open. */
  readonly document: Uint8Array;
  readonly session: OrderedCollaborationSession;
  destroy(): void;
}
