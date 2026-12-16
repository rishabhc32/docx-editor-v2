// A room's close (design D14): the engine's part of it. The host owns the storage: it uploads the
// file this gives, checks the upload, points the room to the new file, and only then deletes the
// old file and the log.

import type { OoxmlPackage } from '../../../store/package/ooxml-package.ts';
import { compactOrdered, type OrderedCompaction } from '../change/compact.ts';
import { orderedCheckpointBytes } from '../compose/checkpoint.ts';
import { wordBaseOf, type OrderedWordBase } from '../model/checkpoint.ts';
import { takeBack, withUndoRecord } from '../model/undo-record.ts';
import { orderedBlobHash } from '../protocol/blobs.ts';
import type { OrderedRoom } from '../room/room.ts';

/** What a room's close gives its host. @public */
export interface OrderedRoomClose {
  /**
   * The room's next file: a checkpoint of version 6 of the cleaned room (`compactOrdered`), which
   * `openOrderedCheckpoint` opens with its base (`wordBase`).
   */
  readonly bytes: Uint8Array;
  /** The SHA-256 of `bytes`, lower-case hex: the host checks its upload against it. */
  readonly sha256: string;
  /** The room's last order number, which the file holds. */
  readonly order: number;
  /** What the cleanup removed. */
  readonly compaction: OrderedCompaction;
  /**
   * The room's base the file names: the one of the open `base` came from
   * (`OrderedWordFile.wordBase`). The host keeps it while any room file names it.
   */
  readonly wordBase: OrderedWordBase;
}

/**
 * The engine's part of a room's close, run when the room orders no more changes: no client is
 * connected, or the host stopped ordering their changes. It cleans the room's document
 * (`compactOrdered`) and writes the next file: a checkpoint of version 6 with the room's last
 * order number, which names the room's base of `base`. Then the cleanup goes back: the room is
 * never seen cleaned, and it is as it was after any outcome.
 *
 * The host opens the next room from the file. It deletes the old file and the log only when the
 * upload of `bytes` gives `sha256` and the room points to the new file. The old file and the log
 * stay the truth until then: a stop at any step loses nothing. The close writes no Word file: a
 * host exports one with `writeOrderedPackage` when it needs one.
 *
 * @param base - The base package of the engine open the room came from (`OrderedWordFile.base`).
 * @throws OrderedRefusal as `writeOrderedCheckpoint` does.
 * @throws RangeError as `writeOrderedCheckpoint` does.
 * @public
 */
export function closeOrderedRoom(room: OrderedRoom, base: OoxmlPackage): OrderedRoomClose {
  const doc = room.document;
  const { order } = room;
  const { sha256, size } = wordBaseOf(base);
  const { value, record } = withUndoRecord(doc, () => ({
    compaction: compactOrdered(doc),
    bytes: orderedCheckpointBytes(doc, base, order),
  }));
  takeBack(doc, record);
  const { compaction, bytes } = value;
  return { bytes, sha256: orderedBlobHash(bytes), order, compaction, wordBase: { sha256, size } };
}
