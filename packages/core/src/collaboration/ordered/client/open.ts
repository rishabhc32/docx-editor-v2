import {
  readOoxmlPackage,
  withPart,
  type OoxmlPackage,
  type OoxmlPackageLimits,
} from '../../../store/package/ooxml-package.ts';
import { normalizeParagraphIdentity } from '../../../store/package/para-id.ts';
import { textboxFallbackExportPackage } from '../../../store/package/textbox-fallback-export.ts';
import { materializeGlossaryPlaceholders } from '../../../store/store/placeholder-materialize.ts';
import { loadOrderedPackage, orderedStoryParts, type OrderedLoadOptions } from '../load/load.ts';
import {
  holdsCheckpointManifest,
  recordWordBase,
  wordBaseBytes,
  wordBaseOf,
  type OrderedWordBase,
  type OrderedWordBaseBytes,
} from '../model/checkpoint.ts';
import type { OrderedDocument } from '../model/types.ts';
import { isCheckpoint, openSnapshot, snapshotHeader } from './open-snapshot.ts';

/** How to open a room's file: the Word file a room is made from, or a checkpoint. @public */
export interface OrderedWordFileOptions {
  /** The room's file number: the room and every client open one file with one number. */
  readonly file: number;
  /** Caps on the package read. A caller may lower the engine's defaults. */
  readonly limits?: OoxmlPackageLimits;
  /** Caps on the load. */
  readonly load?: Omit<OrderedLoadOptions, 'file' | 'placeholders'>;
}

/** How to open a room checkpoint. @public */
export interface OrderedCheckpointOptions extends OrderedWordFileOptions {
  /**
   * The room's base the checkpoint names ({@link orderedCheckpointBase}): the `wordBase` bytes
   * {@link openOrderedWordFile} gave for the Word file the room is made from. The open checks
   * their size and SHA-256.
   */
  readonly wordBase: Uint8Array;
}

/**
 * An opened Word file or room checkpoint: the normalized package and the ordered document loaded
 * from it.
 *
 * @public
 */
export interface OrderedWordFile {
  /**
   * The package the document was loaded from. Compose and save keep its other parts. From a
   * checkpoint, it holds no bytes for the media the checkpoint names by reference: the
   * document's `resources.fileMedia` lists them. A checkpoint written from it names `wordBase`.
   */
  readonly base: OoxmlPackage;
  /**
   * The room's base: from a Word file, its entries with their exact bytes but without the media a
   * checkpoint names by reference (`orderedPackageMedia`, which a host stores in the room's
   * storage), made at its first read, so an open that never reads it pays nothing for it; from a
   * checkpoint, the base it was opened with. A host stores it by its SHA-256 once, at a room's
   * start, and serves it to pages (`wordBase(sha256)`).
   */
  readonly wordBase: OrderedWordBaseBytes;
  readonly document: OrderedDocument;
  /**
   * The room's last order number a checkpoint holds: the room's log after it starts at 1. None
   * for a Word file.
   */
  readonly order?: number;
}

/** Why a Word file or a room checkpoint did not open. @public */
export class OrderedWordFileError extends Error {
  /**
   * The package reader's reason (`zip-limit`, `missing-part`, ...) or `no-main-document`. A Word
   * file that is a checkpoint: `checkpoint`. A checkpoint: `not-checkpoint` (it holds no item
   * list), `checkpoint-format` or `checkpoint-version` (it names another format, or a version this
   * reader does not read: every open refuses by this one a room file of version 5 or older, a
   * Word file with the manifest beside it), `checkpoint-base` (the room's base given is not the
   * one it names, by size or SHA-256), or `checkpoint-content` (it does not read, or does not fit
   * the file).
   */
  readonly reason: string;

  constructor(reason: string) {
    super(`The file cannot be opened: ${reason}`);
    this.name = 'OrderedWordFileError';
    this.reason = reason;
  }
}

/**
 * Open the Word file a room is made from as the room server and every client must, so every copy
 * holds the same items under the same addresses (design D8): the engine's bounded read (the trust
 * boundary), the editor's normalization when it opens a document (a valid `w14:paraId` on every
 * paragraph, an empty control's glossary prompt) and when it saves one (a text box's VML fallback
 * copy in step with its DrawingML copy), and the ordered load under the file's number. A room
 * checkpoint does not open as a Word file: {@link openOrderedCheckpoint} opens it.
 *
 * @throws OrderedWordFileError when the package does not read or has no main document, when it is
 *   a checkpoint (`checkpoint`), or a room file of version 5 or older (`checkpoint-version`).
 * @throws OrderedRefusal when a story is past the load limits.
 * @public
 */
export function openOrderedWordFile(
  bytes: Uint8Array,
  options: OrderedWordFileOptions
): OrderedWordFile {
  if (isCheckpoint(bytes)) {
    throw new OrderedWordFileError('checkpoint');
  }

  return openWordPackage(bytes, options);
}

/**
 * The room's base a room checkpoint names, from its header alone: a caller reads it (a host
 * stores it by its SHA-256, from the `wordBase` {@link openOrderedWordFile} gave), then opens
 * the checkpoint with it ({@link openOrderedCheckpoint}).
 *
 * @throws OrderedWordFileError as {@link openOrderedCheckpoint} does for the header:
 *   `not-checkpoint`, `checkpoint-format`, `checkpoint-version` or `checkpoint-content`.
 * @public
 */
export function orderedCheckpointBase(bytes: Uint8Array): OrderedWordBase {
  if (!isCheckpoint(bytes)) {
    notCheckpoint(bytes);
  }

  return snapshotHeader(bytes).base;
}

/**
 * Open a room checkpoint (`writeOrderedCheckpoint`) with the room's base it names
 * (`options.wordBase`): the document the room saved, field by field, with every address as saved.
 * Its `file` stays the number its loaded spaces hold; the room's own number of the file
 * (`options.file`) moves at each close.
 * No media bytes are read: the base package holds none for the media the checkpoint names by
 * reference, and the document's `resources.fileMedia` lists them; a client reads each one through
 * its `media` reader, and `composeOrderedPackage` and `writeOrderedPackage` put the bytes back in
 * their places.
 *
 * @throws OrderedWordFileError when a package does not read, when the file is not a checkpoint of
 *   this engine's format and version (`not-checkpoint`, `checkpoint-format`, `checkpoint-version`,
 *   `checkpoint-content`), or when `options.wordBase` is not the room's base it names
 *   (`checkpoint-base`).
 * @throws OrderedRefusal when a story is past the load limits.
 * @public
 */
export function openOrderedCheckpoint(
  bytes: Uint8Array,
  options: OrderedCheckpointOptions
): OrderedWordFile {
  if (!isCheckpoint(bytes)) {
    notCheckpoint(bytes, options.limits);
  }

  return openSnapshot(bytes, options.wordBase, options);
}

/**
 * Refuse a file that is no checkpoint, read for its refusals first: a room file of version 5 or
 * older is refused by name.
 */
function notCheckpoint(bytes: Uint8Array, limits?: OoxmlPackageLimits): never {
  readPackage(bytes, limits);
  throw new OrderedWordFileError('not-checkpoint');
}

/**
 * The engine's bounded read of a room's file that holds no item list. A room file of version 5 or
 * older, the Word file with the room's facts beside it in a manifest, does not open: no engine
 * reads it now (design D14).
 */
function readPackage(bytes: Uint8Array, limits: OoxmlPackageLimits = {}): OoxmlPackage {
  const read = readOoxmlPackage(bytes, limits);
  if (!read.ok) {
    throw new OrderedWordFileError(read.reason);
  }

  if (holdsCheckpointManifest(read.package)) {
    throw new OrderedWordFileError('checkpoint-version');
  }

  return read.package;
}

/**
 * A Word file, opened from its normalized package. The room's base keeps the file's own bytes of
 * every entry but the media a checkpoint names by reference: a checkpoint names it, and every later
 * open normalizes it to the trees the room loaded, with the same node ids. So the room, each
 * reopen and the editor alone read one form of the file.
 */
function openWordPackage(bytes: Uint8Array, options: OrderedWordFileOptions): OrderedWordFile {
  const read = readPackage(bytes, options.limits);
  const base = normalizedRoomPackage(read);
  const document = loadOrderedPackage(base, { ...options.load, file: options.file });
  recordWordBase(base, () => wordBaseBytes(read));
  return {
    base,
    document,
    get wordBase() {
      return wordBaseOf(base);
    },
  };
}

/**
 * A read package as every open of a room's file normalizes it, the same bytes to the same trees:
 * the editor's normalization when it opens a document (a valid `w14:paraId` on every paragraph, an
 * empty control's glossary prompt) and when it saves one (a text box's VML fallback copy in step
 * with its DrawingML copy).
 *
 * @throws OrderedWordFileError `no-main-document`.
 */
export function normalizedRoomPackage(pkg: OoxmlPackage): OoxmlPackage {
  let base = pkg;
  const main = base.parts.get(base.mainDocumentPart);
  if (!main) {
    throw new OrderedWordFileError('no-main-document');
  }

  base = withPart(base, materializeGlossaryPlaceholders(base, normalizeParagraphIdentity(main)));
  for (const [name, part] of orderedStoryParts(base)) {
    if (name !== base.mainDocumentPart) {
      base = withPart(base, normalizeParagraphIdentity(part));
    }
  }

  // As a save writes them, so the file the room saves reopens to the same paragraph ids
  return textboxFallbackExportPackage(base);
}
