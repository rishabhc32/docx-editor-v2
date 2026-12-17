import type { CollaborationEditorPosition, CollaborationIdentity } from '../../index.ts';
import type { CollaborationFailureCode } from '../../failure.ts';
import { orderedSeenCards } from '../change/apply-decide.ts';
import { orderedKindSpecOf } from '../change/kinds/registry.ts';
import {
  isOrderedEditChange,
  type OrderedChange,
  type OrderedDecideChange,
  type OrderedStampedChange,
} from '../change/types.ts';
import { orderedPackageBytes } from '../compose/package.ts';
import { orderedNamedMedia } from '../model/file-media.ts';
import { checkedPerson, type OrderedPerson } from '../model/person.ts';
import type { OrderedDocument } from '../model/types.ts';
import {
  ORDERED_PROTOCOL_VERSION,
  type OrderedPresenceState,
  type OrderedReloadReason,
  type OrderedRefuseMessage,
  type OrderedServerMessage,
  type OrderedWelcomeMessage,
} from '../protocol/messages.ts';
import { placeOfPoint, type OrderedPlacedRange } from './caret.ts';
import {
  followReason,
  followResult,
  nextCopy,
  type OrderedFollowing,
  type OrderedNextCopy,
} from './follow.ts';
import { checkedIdentity, defaultParagraphStyle, sessionNamespace } from './identity.ts';
import {
  defaultOrderedSchedule,
  OrderedFrameError,
  OrderedLink,
  OrderedRoomFileUnavailable,
  type OrderedReconnect,
  type OrderedSchedule,
} from './link.ts';
import {
  openOrderedCheckpoint,
  orderedCheckpointBase,
  OrderedWordFileError,
  type OrderedWordFile,
} from './open.ts';
import { OrderedRefusal } from '../model/refusal.ts';
import type { OrderedBlobRefusalCode } from '../protocol/blobs.ts';
import { OrderedMediaReads, type OrderedMediaReadResult } from './media-reads.ts';
import { OrderedMediaUploads, type OrderedMediaUploadResult } from './media-uploads.ts';
import { OrderedDirty, OrderedPublisher } from './publish.ts';
import type { OrderedClientRefusalReport } from './refusal.ts';
import { OrderedReplica, OrderedReplicaDiverged, type OrderedReplicaOptions } from './replica.ts';
import { OrderedSessionBase, type OrderedSessionCore } from './session.ts';
import type {
  OrderedCollaborationHandle,
  OrderedCollaborationOptions,
  OrderedCollaborationSession,
} from './types.ts';

export type {
  OrderedCollaborationHandle,
  OrderedCollaborationOptions,
  OrderedCollaborationSession,
} from './types.ts';

const RELOAD_CODES: Readonly<Record<OrderedReloadReason, CollaborationFailureCode>> = {
  version: 'protocol-version-mismatch',
  file: 'room-generation-changed',
  protocol: 'collaboration-format-mismatch',
  closed: 'room-generation-changed',
  writer: 'room-generation-changed',
  // The room stopped queueing for a client that read too slowly: the copy is sound, the link
  // was not
  slow: 'transport',
};

/**
 * The session follows the room's messages: changes, refusals, saves, presence, and `reload`. It
 * follows the room to its next file, and joins again after a takeover or a slow read; any other
 * `reload` stops it, and it keeps the unsent changes for the host.
 */
class OrderedClientSession extends OrderedSessionBase implements OrderedCollaborationSession {
  readonly namespace: string;
  readonly #options: OrderedCollaborationOptions;
  readonly #person: OrderedPerson;
  readonly #link: OrderedLink;
  /** Decisions sent that the room has not answered. */
  readonly #requests = new Set<string>();
  /** Decisions that wait for this person's earlier changes to go (`#sendDecisions`). */
  #waiting: OrderedDecideChange[] = [];
  #unsent: readonly OrderedChange[] = [];
  /** A reload or a fatal error stopped the link: `#unsent` names what was not ordered. */
  #ended = false;
  #presence: OrderedPresenceState | null = null;
  #presenceQueued = false;
  #joinTarget = 0;
  /**
   * The room's file number the copy opened. Not the document's own `file`: a room's file keeps
   * the spaces of the first Word file it came from. Before the first join, file 1: the room then
   * sends its current file.
   */
  #file = 1;
  #reads: OrderedMediaReads;
  #uploads: OrderedMediaUploads;
  readonly #schedule: OrderedSchedule | null;
  #joined: { resolve: () => void; reject: (error: unknown) => void } | null = null;
  /** The room welcomed this connection: its frames since reach the copy in order. */
  #welcomed = false;
  /** Connections opened so far: a welcome that waited on a file read belongs to the one it came on. */
  #connections = 0;
  /** The base of the room's file, by SHA-256: a close keeps it, and the next file opens over it. */
  #wordBase: { readonly sha256: string; readonly bytes: Uint8Array } | null = null;
  /**
   * Why the room said to join again (`reload` with `file`, `writer` or `slow`), until a `welcome`
   * comes. With `file`, the room moved to its next file: the next join opens it.
   */
  #reloaded: OrderedReloadReason | null = null;
  /** What the follow did, reported once the copy caught up with the next file. */
  #followed: OrderedFollowing | null = null;

  constructor(
    options: OrderedCollaborationOptions,
    identity: CollaborationIdentity,
    namespace: string,
    schedule: OrderedSchedule | null
  ) {
    const documentId = (options.documentId ?? options.room).trim();
    super({
      documentId,
      sessionId: options.sessionId ?? `${namespace}-session`,
      identity,
      offlineEditing: options.offlineEditing !== false,
      suggests: options.suggests === true,
      ...(options.onRefused === undefined ? {} : { onRefused: options.onRefused }),
      send: (changes) => this.#link.sendChanges(changes),
      sendPresence: (state) => this.#sendPresence(state),
    });
    if (documentId.length === 0 || documentId.length > 256)
      throw new RangeError('A document id has 1 to 256 characters.');
    this.namespace = namespace;
    this.#options = options;
    this.#person = checkedPerson(
      options.person ?? { id: identity.actorId, name: identity.name, org: '' }
    );
    this.#reads = this.#newReads();
    this.#schedule = schedule;
    this.#uploads = this.#newUploads();
    this.#link = new OrderedLink(
      options.transport,
      {
        hello: () => ({
          v: ORDERED_PROTOCOL_VERSION,
          type: 'hello',
          room: options.room,
          file: this.#file,

          // A page that follows the room to its next file holds nothing of it yet
          last: this.#reloaded === 'file' ? 0 : (this.core?.replica.saved ?? 0),
          code: options.code,
          namespace,
        }),
        message: (message) => this.#message(message),
        opened: () => {
          this.#connections += 1;
          if (this.#presence !== null) this.#queuePresence();
        },
        closed: (reason, next) => this.#closed(reason, next),
        failed: (error) => this.#failed(error),
      },
      schedule,
      options.reconnectDelays
    );
  }

  /** Connect and wait for the first `welcome` and its catch-up. */
  join(): Promise<void> {
    return new Promise((resolve, reject) => {
      this.#joined = { resolve, reject };
      this.#link.start();
    });
  }

  documentBytes(): Uint8Array {
    const core = this.core;
    if (!core) throw new Error('The room is not open yet.');

    // Media whose bytes the copy has not read yet is left out of the editor's first document
    return orderedPackageBytes(core.replica.doc, core.base, {
      missing: 'skip',
      blobs: (sha256) => this.media.bytes(sha256),
    });
  }

  order(): number {
    return this.core?.replica.confirmed ?? 0;
  }

  orderedDocument(): OrderedDocument {
    const core = this.core;
    if (!core) throw new Error('The room is not open yet.');
    return core.replica.doc;
  }

  unsentChanges(): readonly OrderedChange[] {
    return this.core && !this.#ended ? this.core.replica.pending() : this.#unsent;
  }

  unsentDecisions(): readonly string[] {
    return this.#waiting.map(({ id }) => id);
  }

  reconnect(): void {
    if (!this.destroyed) {
      this.#welcomed = false;
      this.#link.reconnect();
    }
  }

  // ---- the room's messages ----

  async #message(message: OrderedServerMessage): Promise<void> {
    if (this.destroyed) return;
    switch (message.type) {
      case 'welcome':
        try {
          await this.#welcome(message);
        } catch (error) {
          // After the first join, the host could not give the room's file now (a file the room
          // moved on from, a restart): a passing fault, as a dropped link is; the next welcome
          // names the file. A first join ends by name, and the host decides whether to try again
          if (!(error instanceof OrderedRoomFileUnavailable) || !this.core) {
            throw error;
          }

          this.#link.drop(error.message);
        }

        return;
      case 'changes':
        this.#changes(message.changes);
        return;
      case 'refuse':
        this.#refuse(message);
        return;
      case 'saved':
        this.core?.replica.markSaved(message.n);
        return;
      case 'presence':
        if (this.presence.take(message, this.namespace)) {
          this.notifyParticipants();
          this.notifySelections();
        }

        return;
      case 'reload':
        this.#reload(message.reason);
        return;
      case 'event':
        try {
          this.#options.onEvent?.(message.event);
        } catch {
          // A failing host callback must not stop the session
        }

        return;
      case 'ack':
        // The room's `changes` order the person's own changes too; an ack only confirms
        return;
    }
  }

  async #welcome(message: OrderedWelcomeMessage): Promise<void> {
    const core = this.core;
    if (!core) {
      await this.#firstWelcome(message);
    } else if (message.file !== this.#file) {
      await this.#follow(message);
    } else {
      this.#rejoin(message, core);
    }
  }

  /**
   * The first join: read the room's file and the base it names, open them as the room does, and
   * catch up.
   */
  async #firstWelcome(message: OrderedWelcomeMessage): Promise<void> {
    const opened = await this.#openRoomFile(message);
    if (!opened) {
      return;
    }

    this.#file = message.file;
    const replica = new OrderedReplica({ doc: opened.document, ...this.#replicaSettings(message) });
    this.core = {
      replica,
      base: opened.base,
      defaultParagraphStyle: defaultParagraphStyle(opened.base),
    };

    // The room's storage holds the media a checkpoint names: a copy of it needs no upload
    this.#storageHolds(orderedNamedMedia(opened.document));
    this.publisher = new OrderedPublisher(opened.document, opened.base, {
      blobs: (sha256) => this.media.bytes(sha256),
    });
    this.#reads.connect(message.blobs ?? null, this.#options.media ?? null);
    this.#uploads.connect(message.blobs ?? null);
    this.#joinTarget = message.n;
    this.#take(message.changes);
    replica.markSaved(message.saved);
    this.#welcomedNow();
    this.#settleJoin();
  }

  /**
   * Read the room's file `welcome` names and open it over its base: the base the session holds
   * when the file names it, else the host's. Null when the session ended meanwhile, or another
   * connection opened: its own welcome comes next.
   */
  async #openRoomFile(message: OrderedWelcomeMessage): Promise<OrderedWordFile | null> {
    const connection = this.#connections;
    const bytes = await hostRead(() => this.#options.roomFile(message.location, message.file));
    const { sha256 } = orderedCheckpointBase(bytes);
    const held = this.#wordBase?.sha256 === sha256 ? this.#wordBase.bytes : null;
    const wordBase = held ?? (await hostRead(() => this.#options.wordBase(sha256)));
    if (this.destroyed || connection !== this.#connections) {
      return null;
    }

    const opened = openOrderedCheckpoint(bytes, {
      file: message.file,
      wordBase,
      ...(this.#options.limits === undefined ? {} : { limits: this.#options.limits }),
    });
    this.#wordBase = { sha256, bytes: wordBase };
    return opened;
  }

  /**
   * A join onto the room's next file (design D14): open it, put its copy in place of this one with
   * this person's changes the room did not order, and catch up. The session says what it did
   * with them, and sends them, once the copy caught up (`#settleJoin`).
   */
  async #follow(message: OrderedWelcomeMessage): Promise<void> {
    const opened = await this.#openRoomFile(message);
    if (!opened) {
      return;
    }

    // What the room's storage holds: the media the file names, before the carried changes apply
    const stored = orderedNamedMedia(opened.document);

    // A follow the room closed again during is told first: each follow is told once
    this.#reportFollow();
    const decisions = [...this.#requests, ...this.#waiting.map(({ id }) => id)];
    let copy: OrderedNextCopy;
    try {
      copy = this.replaceCore((replaced) =>
        nextCopy(replaced, opened, this.#replicaSettings(message), message.changes)
      );
    } catch (error) {
      if (error instanceof OrderedReplicaDiverged) {
        this.#fatal('remote-apply-failed', error.message);
        return;
      }

      throw error;
    }

    this.#followed = { file: message.file, plan: copy.plan, refused: copy.refused, decisions };
    this.#waiting = [];
    this.#requests.clear();
    this.#reloaded = null;
    this.#file = message.file;

    // The storage holds only what the next file names: a carried change uploads its media again
    this.#reads.stop();
    this.#reads = this.#newReads();
    this.#uploads.stop();
    this.#uploads = this.#newUploads();
    this.#storageHolds(stored);
    this.#reads.connect(message.blobs ?? null, this.#options.media ?? null);
    this.#uploads.connect(message.blobs ?? null);
    this.#joinTarget = message.n;
    this.#reads.readMissing(opened.document);
    copy.core.replica.markSaved(message.saved);
    this.#welcomedNow();
    this.#settleJoin();
  }

  /**
   * The media the room's storage holds as this copy joins: no other blob counts as stored, so a
   * change that names one uploads it first. An upload on its way goes on. A refusal stays.
   */
  #storageHolds(stored: Iterable<string>): void {
    this.media.forgetStored();
    for (const sha256 of stored) {
      this.media.markStored(sha256);
    }
  }

  /** The replica's settings for a copy of the room's file `welcome` names. */
  #replicaSettings(message: OrderedWelcomeMessage): Omit<OrderedReplicaOptions, 'doc' | 'counter'> {
    return {
      person: this.#person,
      namespace: this.namespace,
      now: this.#options.now ?? (() => Date.now()),
      ...(this.#options.onApplyError === undefined
        ? {}
        : { onApplyError: this.#options.onApplyError }),
      ...(message.contentLockPolicy === undefined
        ? {}
        : { contentLockPolicy: message.contentLockPolicy }),
    };
  }

  /** The room welcomed this connection, and the copy took its welcome. */
  #welcomedNow(): void {
    this.#welcomed = true;
    this.#link.welcomed();
  }

  /**
   * A join after a dropped link, or after a `reload` whose room kept its file: go back to the
   * save, take the room's order. A first join or a follow not settled yet settles here.
   */
  #rejoin(message: OrderedWelcomeMessage, core: OrderedSessionCore): void {
    const replica = core.replica;
    this.#reloaded = null;
    if (message.n < replica.saved) {
      this.#fatal(
        'room-generation-changed',
        `the room is at ${message.n}, before its save at ${replica.saved}`
      );
      return;
    }

    // A restart may have lost what came after the save: back to it, then the room's order
    this.#reads.connect(message.blobs ?? null, this.#options.media ?? null);
    this.#uploads.connect(message.blobs ?? null);
    const held = this.holdSelection();
    this.dirty(replica.rollbackToSaved());

    // A restarted room's storage may not hold an upload no change named yet: what the save names
    // stays stored, and a change that names anything else uploads it again
    this.#storageHolds(orderedNamedMedia(replica.doc));
    this.#take(message.changes, held);

    // The catch-up did not apply: the session ended
    if (this.#ended) {
      return;
    }

    replica.markSaved(message.saved);
    this.#welcomedNow();
    if (this.#joined || this.#followed) {
      this.#joinTarget = message.n;
      this.#settleJoin();
    } else {
      this.setStatus('ready');
      this.sendQueued();
    }
  }

  /** The room's changes: take back, apply, apply again, publish. */
  #take(changes: readonly OrderedStampedChange[], held = this.holdSelection()): void {
    const replica = this.core?.replica;
    if (!replica) return;
    try {
      const cycle = replica.receive(changes);
      this.dirty(cycle.dirty);
      for (const refused of cycle.refused) this.reportRefusal(refused);
    } catch (error) {
      if (error instanceof OrderedReplicaDiverged) {
        this.#fatal('remote-apply-failed', error.message);
        return;
      }

      throw error;
    }

    this.publishNow(null, held);
    this.#reads.readMissing(replica.doc);
  }

  #changes(changes: readonly OrderedStampedChange[]): void {
    if (!this.core) return;

    // A decision the room ordered is answered
    for (const change of changes) this.#requests.delete(change.id);
    this.#take(changes);
    this.#settleJoin();

    // A change the room's changes took away may have held others back
    this.sendQueued();
  }

  #refuse(message: OrderedRefuseMessage): void {
    const replica = this.core?.replica;
    if (!replica) return;
    const ids = new Set<string>();
    for (const refusal of message.refusals) {
      // A batch refused before its ids could be read: this client sent what it cannot send
      if (refusal.id === null) {
        this.#fatal(
          'collaboration-format-mismatch',
          `the room cannot read a batch: ${refusal.code}`
        );
        return;
      }

      this.reportRefusal({
        code: 'ordered-refused',
        reason: refusal.reason ?? refusal.code,
        ...(refusal.detail === undefined ? {} : { detail: refusal.detail }),
        change: refusal.id,
      });
      if (this.#requests.delete(refusal.id)) continue;
      ids.add(refusal.id);
    }

    if (ids.size === 0) {
      return;
    }

    this.#takeBack(replica, ids);
    this.sendQueued();
  }

  /** Take back the person's refused changes by name, and publish what is left. */
  #takeBack(replica: OrderedReplica, ids: ReadonlySet<string>): void {
    const held = this.holdSelection();
    const cycle = replica.refuse(ids);
    this.dirty(cycle.dirty);
    for (const refused of cycle.refused) {
      this.reportRefusal(refused);
    }

    this.publishNow(null, held);
  }

  /**
   * The copy caught up with the room's order at its join: the session is ready. A follow to the
   * room's next file says what it did with the carried changes first, and sends them.
   */
  #settleJoin(): void {
    const joined = this.#joined;
    const followed = this.#followed !== null;
    const core = this.core;
    if ((!joined && !followed) || !core || core.replica.confirmed < this.#joinTarget) {
      return;
    }

    this.#joined = null;
    this.#reportFollow();
    this.setStatus('ready');
    joined?.resolve();
    if (followed) {
      this.sendQueued();
    }
  }

  /** Tell the host what the last follow did, once. */
  #reportFollow(): void {
    const followed = this.#followed;
    if (!followed) {
      return;
    }

    this.#followed = null;
    try {
      this.#options.onFileFollowed?.(followResult(followed));
    } catch {
      // A failing host callback must not stop the session
    }
  }

  /**
   * The room said to load again. A room that moved to its next file, or that another process took
   * or that dropped a slow page, closes the connection next, and the link joins again: onto the
   * next file, or onto the same file after its save. Any other reason ends the session.
   */
  #reload(reason: OrderedReloadReason): void {
    if (reason === 'file' || reason === 'writer' || reason === 'slow') {
      // Before the first join there is nothing to follow: the next join opens the current file
      if (this.core) {
        this.#reloaded = this.#reloaded === 'file' ? 'file' : reason;
        this.setStatus('disconnected', RELOAD_CODES[reason], `reload: ${reason}`);
      }

      return;
    }

    this.#unsent = this.core?.replica.pending() ?? [];
    this.#ended = true;
    this.#link.stop();
    this.#uploads.stop();
    this.setStatus('error', RELOAD_CODES[reason], `reload: ${reason}`);
    this.#joined?.reject(new Error(`The room asked for a reload: ${reason}.`));
    this.#joined = null;
    try {
      this.#options.onReload?.(reason, this.#unsent);
    } catch {
      // A failing host callback must not stop the session
    }
  }

  #fatal(code: CollaborationFailureCode, detail: string): void {
    this.#unsent = this.core?.replica.pending() ?? [];
    this.#ended = true;
    this.#link.stop();
    this.#uploads.stop();
    this.setStatus('error', code, detail.slice(0, 300));
    this.#joined?.reject(new Error(detail));
    this.#joined = null;
  }

  /**
   * Changes go only on a connection the room welcomed, after the join put the person's own lost
   * changes first, and not while the session follows the room to its next file.
   */
  protected override sendQueued(): void {
    if (this.#welcomed && this.#reloaded !== 'file' && this.#followed === null) {
      super.sendQueued();
      this.#sendDecisions();
    }
  }

  /**
   * Send the decisions that wait, once every earlier change of this person went: a decision never
   * passes one, so the counters of the room's next file tell what the room answered (design D14).
   */
  #sendDecisions(): void {
    const replica = this.core?.replica;
    for (const change of [...this.#waiting]) {
      const sent =
        replica?.sentBefore(change.id) &&
        this.#link.send({ v: ORDERED_PROTOCOL_VERSION, type: 'decide', change });
      if (!sent) {
        return;
      }

      this.#waiting.shift();
      this.#requests.add(change.id);
    }
  }

  /** A carried change that does not apply on the room's next file is told in the follow's result. */
  protected override reportRefusal(report: OrderedClientRefusalReport): void {
    const followed = this.#followed;
    const id = report.change;
    if (
      followed &&
      id !== undefined &&
      followed.plan.adopt.some(({ change }) => change.id === id)
    ) {
      followed.refused.set(id, followReason(report));
      return;
    }

    super.reportRefusal(report);
  }

  // ---- media (design D14) ----

  /** The reads from the room's media location: one queue for each room file the session follows. */
  #newReads(): OrderedMediaReads {
    return new OrderedMediaReads(this.media, (result) => this.#mediaRead(result));
  }

  /** The uploads to the room's media location: one queue for each room file the session follows. */
  #newUploads(): OrderedMediaUploads {
    return new OrderedMediaUploads(
      this.#options.upload,
      this.#schedule,
      this.#options.reconnectDelays,
      (sha256, result) => this.#uploaded(sha256, result)
    );
  }

  /** A change waits until the room stores the media it names; its upload starts here. */
  protected override mediaReady(change: OrderedChange): boolean {
    if (!isOrderedEditChange(change)) return true;
    const hashes = orderedKindSpecOf(change.kind)?.blobs?.(change) ?? [];
    return hashes.length === 0 || this.media.ready(hashes, (blob) => this.#uploads.start(blob));
  }

  /** The storage's answer to an upload: the changes that wait for it go, or are taken back. */
  #uploaded(sha256: string, result: OrderedMediaUploadResult): void {
    if (this.destroyed) {
      return;
    }

    if (result.stored) {
      this.media.markStored(sha256);
      this.sendQueued();
      return;
    }

    this.#blobRefused(sha256, result.code);
  }

  /**
   * The storage refused a blob: the person's changes that name it cannot go. They are taken back
   * by name, as a room's refusal is, and the changes after them are sent.
   */
  #blobRefused(sha256: string, code: OrderedBlobRefusalCode): void {
    this.media.markRefused(sha256, code);
    const replica = this.core?.replica;
    if (!replica) return;
    const ids = new Set<string>();
    for (const change of replica.pending()) {
      if (!isOrderedEditChange(change)) continue;
      if (orderedKindSpecOf(change.kind)?.blobs?.(change).includes(sha256)) ids.add(change.id);
    }

    for (const id of ids)
      this.reportRefusal({
        code: 'ordered-refused',
        reason: 'blob-refused',
        detail: code,
        change: id,
      });
    if (ids.size === 0) {
      return;
    }

    this.#takeBack(replica, ids);
    this.sendQueued();
  }

  /** A picture read back from the room: shown at once, or reported by name. */
  #mediaRead(result: OrderedMediaReadResult): void {
    if (this.destroyed) return;
    if (!result.ok) {
      this.report({ code: 'ordered-refused', reason: result.reason, detail: result.sha256 });
      return;
    }

    // The media part and its relationship are written at the next publish
    const dirty = new OrderedDirty();
    dirty.stale = true;
    this.dirty(dirty);
    this.publishNow();
  }

  /** Every picture read the session started so far, settled. */
  mediaSettled(): Promise<void> {
    return this.#reads.settled();
  }

  #closed(reason: string, next: OrderedReconnect | null): void {
    if (this.presence.clear()) {
      this.notifyParticipants();
      this.notifySelections();
    }

    this.#welcomed = false;
    this.core?.replica.markAllUnsent();

    // The detail says which try comes next and when, so a host can show a room that keeps
    // closing the page. A page that follows the room to its next file says so
    const detail = next
      ? `${reason.slice(0, 160)}; try ${next.attempt} in ${(next.delayMs / 1000).toFixed(1)} s`
      : reason.slice(0, 200);
    const code = this.#reloaded === null ? 'transport-disconnected' : RELOAD_CODES[this.#reloaded];
    if (this.core && this.statusState.status() !== 'error') {
      this.setStatus('disconnected', code, detail);
    }
  }

  #failed(error: unknown): void {
    const message = error instanceof Error ? error.message : 'failed';
    if (error instanceof OrderedFrameError) {
      this.#fatal('collaboration-format-mismatch', message);
    } else if (error instanceof OrderedRoomFileUnavailable) {
      this.#fatal('blob-read', message);
    } else if (error instanceof OrderedWordFileError || error instanceof OrderedRefusal) {
      // The room's file does not open, or is past the load limits
      this.#fatal('invalid-baseline', message);
    } else {
      this.#fatal('remote-apply-failed', error instanceof Error ? error.name : 'failed');
    }
  }

  // ---- presence and requests ----

  #sendPresence(state: OrderedPresenceState | null): void {
    this.#presence = state;
    this.#queuePresence();
  }

  #queuePresence(): void {
    if (this.#presenceQueued) return;
    this.#presenceQueued = true;
    void Promise.resolve().then(() => {
      this.#presenceQueued = false;
      this.#link.send({
        v: ORDERED_PROTOCOL_VERSION,
        type: 'presence',
        namespace: this.namespace,
        state: this.#presence,
      });
    });
  }

  requestDecision(suggestion: string, status: 'accepted' | 'rejected'): string | null {
    return this.requestDecisions([suggestion], status);
  }

  requestDecisions(suggestions: readonly string[], status: 'accepted' | 'rejected'): string | null {
    const core = this.core;
    const open = this.#link.open && this.#welcomed;
    if (!core || !open || this.#reloaded !== null || this.#followed !== null) {
      return null;
    }

    const cards = orderedSeenCards(core.replica.doc, suggestions);
    if (cards.length === 0) {
      return null;
    }

    const change = this.validate({
      v: 1,
      id: core.replica.nextId(),
      kind: 'decide',
      cards,
      status,
    });
    if (change.kind !== 'decide') {
      return null;
    }

    this.#waiting.push(change);
    this.sendQueued();
    return change.id;
  }

  addComment(
    text: string,
    from: CollaborationEditorPosition,
    to: CollaborationEditorPosition
  ): string | null {
    const doc = this.core?.replica.doc;
    if (!doc) {
      return null;
    }

    const start = placeOfPoint(doc, from, null);
    const end = placeOfPoint(doc, to, null);
    if (!start || !end || start.story !== end.story) {
      return null;
    }

    return this.#newThread(text, { story: start.story, from: start.place, to: end.place });
  }

  addSelectionComment(text: string): string | null {
    const range = this.selectionRange();
    return range ? this.#newThread(text, range) : null;
  }

  #newThread(text: string, range: OrderedPlacedRange): string | null {
    const added = this.writeComment({
      kind: 'comment',
      part: range.story,
      from: range.from,
      to: range.to,
      text,
    });
    return added?.[0] ?? null;
  }

  replyToComment(comment: string, text: string): string | null {
    return this.writeComment({ kind: 'comment-reply', comment, text })?.[0] ?? null;
  }

  resolveComment(comment: string, note?: string): boolean {
    const body = note === undefined ? { comment } : { comment, note };
    return this.writeComment({ kind: 'comment-resolve', ...body }) !== null;
  }

  override destroy(): void {
    if (this.destroyed) return;
    super.destroy();
    this.#link.stop();
    this.#uploads.stop();
    this.#joined?.reject(new Error('The session was destroyed.'));
    this.#joined = null;
  }
}

/** A file the host reads for the client: a failure is the host's, not the file's. */
async function hostRead(read: () => Promise<Uint8Array>): Promise<Uint8Array> {
  try {
    return await read();
  } catch (error) {
    throw new OrderedRoomFileUnavailable(error);
  }
}

/**
 * Join an ordered room: connect, read the room's file, catch up, and return the document
 * for the editor with the session to give the editor's collaboration module.
 *
 * @throws RangeError for an invalid identity, person, namespace or document id.
 * @throws Error when the room asks for a reload, the join times out, or the copy cannot follow.
 * @public
 */
export async function createOrderedCollaboration(
  options: OrderedCollaborationOptions
): Promise<OrderedCollaborationHandle> {
  const identity = checkedIdentity(options.identity);
  const namespace = sessionNamespace(identity.actorId, options.namespace);
  const schedule = options.schedule === undefined ? defaultOrderedSchedule() : options.schedule;
  const joinTimeoutMs = options.joinTimeoutMs ?? 30_000;
  const session = new OrderedClientSession(options, identity, namespace, schedule);
  const cancel = schedule?.(() => {
    if (session.status() === 'initializing') {
      session.destroy();
    }
  }, joinTimeoutMs);
  try {
    await session.join();

    // The pictures of the catch-up, read before the editor's first document, for at most the
    // join timeout: a picture read later shows then, and one that does not read is reported
    let stopWaiting: (() => void) | undefined;
    await Promise.race([
      session.mediaSettled(),
      new Promise<void>((resolve) => {
        stopWaiting = schedule?.(resolve, joinTimeoutMs);
      }),
    ]);
    stopWaiting?.();
  } catch (error) {
    session.destroy();
    throw error;
  } finally {
    cancel?.();
  }

  return Object.freeze({
    document: session.documentBytes(),
    session,
    destroy: () => session.destroy(),
  });
}
