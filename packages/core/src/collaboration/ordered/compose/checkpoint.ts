// Writes a room checkpoint (design D14): the item list as data (version 6).

import type { OoxmlPackage } from '../../../store/package/ooxml-package.ts';
import { wordBaseOf } from '../model/checkpoint.ts';
import { fileMediaAt, partReferences } from '../model/file-media.ts';
import type { OrderedFileMedia, OrderedMediaReference } from '../model/resources.ts';
import { snapshotJsonBytes } from '../model/snapshot-write.ts';
import type { OrderedDocument } from '../model/types.ts';
import { withFileMediaPlaces } from './file-media.ts';

/** A media part of a package, as a checkpoint names it, with its bytes. @public */
export interface OrderedPackageMedia extends OrderedMediaReference {
  readonly bytes: Uint8Array;
}

/**
 * The media parts of a package that a checkpoint names by reference, in the package's order:
 * each part of a type the room stores (`OrderedMediaType`) that the package holds as bytes, with
 * at least one byte. Every other part stays inside a checkpoint: fonts, the thumbnail (and any
 * part the package root relates), an ink part (the package reader reads it as XML), and a type
 * the room does not store. The bytes are not checked: a file's own pictures are kept as they
 * are. A host stores each one under its SHA-256 once, when a room is made from the Word file,
 * before it writes the first checkpoint. Neither a package opened from a checkpoint nor the room's
 * base (`OrderedWordFile.wordBase`) holds any of them.
 *
 * @public
 */
export function orderedPackageMedia(pkg: OoxmlPackage): OrderedPackageMedia[] {
  const referenceOf = partReferences(pkg);
  const out: OrderedPackageMedia[] = [];
  for (const [part, bytes] of pkg.partBytes) {
    const reference = referenceOf(part, bytes);
    if (reference !== null) {
      out.push({ ...reference, bytes });
    }
  }

  return out;
}

/** How {@link writeOrderedCheckpoint} writes a checkpoint. @public */
export interface OrderedCheckpointWriteOptions {
  /** Takes the bytes of the checkpoint, all at once. */
  readonly write: (bytes: Uint8Array) => Promise<void>;
  /**
   * The room's last order number, which the checkpoint holds: the room's log after it starts at
   * 1 again. Default 0, as for a room's first file, which no change came before.
   */
  readonly order?: number;
}

/**
 * The whole document as a room checkpoint, handed to `options.write`: the room's item list as
 * data (every stored field of the document, as JSON text), whose Word XML names the parts of
 * `base`. Its header names the room's base of `base` (SHA-256 and size,
 * `OrderedWordFile.wordBase`): the Word file the room was first opened from without these media,
 * which the checkpoint does not hold. A host stores the base by its SHA-256 and keeps it while any
 * checkpoint names it. The checkpoint names the base's media of a type the room stores by
 * reference (part name, SHA-256, content type, size, place), and the room's storage holds the
 * bytes, as it holds those of media a change added. Word does not open a checkpoint;
 * {@link openOrderedCheckpoint} does, with its base, to the same document. A room's close writes
 * one with {@link closeOrderedRoom}, which cleans the room first. A host may compress the file for
 * storage; the engine reads and writes it as it is.
 *
 * @param base - The base package of an engine open of the room's file (`OrderedWordFile.base`).
 * @throws OrderedRefusal `too-many-items` when the checkpoint is past the engine's limit of one
 *   part (64 MiB), which no open reads. Nothing is written: the host keeps its last checkpoint
 *   and the room's log.
 * @throws RangeError when `options.order` is not a whole number from 0, or when `base` is not the
 *   base package of an engine open.
 * @public
 */
export async function writeOrderedCheckpoint(
  doc: OrderedDocument,
  base: OoxmlPackage,
  options: OrderedCheckpointWriteOptions
): Promise<void> {
  await options.write(orderedCheckpointBytes(doc, base, options.order ?? 0));
}

/** The bytes of `writeOrderedCheckpoint`, at once: a checkpoint holds no media bytes. */
export function orderedCheckpointBytes(
  doc: OrderedDocument,
  base: OoxmlPackage,
  order: number
): Uint8Array {
  if (!Number.isSafeInteger(order) || order < 0) {
    throw new RangeError('A checkpoint needs an order number from 0.');
  }

  return snapshotJsonBytes(doc, base, fileMediaOf(doc, base), order, wordBaseOf(base));
}

/**
 * The base's media of a type the room stores, by reference, each at its place among the base's
 * entries: the file's own that the package holds no bytes for (from a checkpoint), and those whose
 * bytes it holds (from a Word file), which the host stored when it made the room.
 */
function fileMediaOf(doc: OrderedDocument, base: OoxmlPackage): OrderedFileMedia[] {
  const pkg = withFileMediaPlaces(base, doc);
  const referenceOf = partReferences(pkg);
  const media: OrderedFileMedia[] = [];
  let entry = 0;
  for (const [name, data] of pkg.partBytes) {
    const reference = fileMediaAt(doc, name) ?? referenceOf(name, data);
    if (reference !== null) {
      const { part, contentType, sha256, size } = reference;
      media.push({ part, contentType, sha256, size, entry });
    }

    entry += 1;
  }

  return media;
}
