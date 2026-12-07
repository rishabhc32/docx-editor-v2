// The room's base (design D14): its name, its bytes, and what an open checks of a room's file (the
// manifest of a room file of version 5 or older, which no engine reads now, and the media a
// checkpoint names by reference).

import type { OoxmlPackage } from '../../../store/package/ooxml-package.ts';
import { normalizePartName, partNameKey } from '../../../store/package/opc-names.ts';
import { resolveContentTypeOf } from '../../../store/package/package-edit.ts';
import { writeZip } from '../../../store/package/zip.ts';
import { orderedBlobHash } from '../protocol/blobs.ts';
import { partReferences, referencedMediaType } from './file-media.ts';
import type { OrderedFileMedia } from './resources.ts';

/**
 * The room's base a room checkpoint names: the Word file the room was first opened from (the
 * upload) without the media a checkpoint names by reference, whose bytes the room's storage holds.
 * The checkpoint's Word XML names its parts. A host stores it by its SHA-256 and gives it to every
 * open of the checkpoint.
 *
 * @public
 */
export interface OrderedWordBase {
  /** The SHA-256 of the bytes, as 64 lower-case hex digits. */
  readonly sha256: string;
  /** The number of bytes. */
  readonly size: number;
}

/** The room's base, with its bytes: what a host stores once, at a room's start. @public */
export interface OrderedWordBaseBytes extends OrderedWordBase {
  /** The bytes: a Word package with no media a checkpoint names by reference. */
  readonly bytes: Uint8Array;
}

/** The room's base of each base package an open gave, made at its first use. */
const WORD_BASES = new WeakMap<OoxmlPackage, () => OrderedWordBaseBytes>();

/**
 * Record that `base`, which an open gives, has the room's base that `make` gives. It is made once,
 * at the first `wordBaseOf`: an open whose base no one asks for (a page's) never makes it.
 */
export function recordWordBase(base: OoxmlPackage, make: () => OrderedWordBaseBytes): void {
  let made: OrderedWordBaseBytes | undefined;
  WORD_BASES.set(base, () => (made ??= make()));
}

/**
 * The room's base of a Word file read as `pkg`: its entries in their order, each with the bytes
 * the read gave, without the media a checkpoint names by reference. So the base holds no picture
 * of the room's storage, and every other part reads as it reads from the Word file.
 */
export function wordBaseBytes(pkg: OoxmlPackage): OrderedWordBaseBytes {
  const referenceOf = partReferences(pkg);
  const entries = new Map<string, Uint8Array>();
  for (const [name, data] of pkg.partBytes) {
    if (referenceOf(name, data) === null) {
      entries.set(name, data);
    }
  }

  const bytes = writeZip(entries);
  return { bytes, ...wordBaseName(bytes) };
}

/**
 * The room's base of `base`.
 *
 * @throws RangeError when no engine open gave `base`.
 */
export function wordBaseOf(base: OoxmlPackage): OrderedWordBaseBytes {
  const made = WORD_BASES.get(base);
  if (made === undefined) {
    throw new RangeError('A checkpoint needs the base package an open of the room gave.');
  }

  return made();
}

/** How a checkpoint names the room's base `bytes`. */
export function wordBaseName(bytes: Uint8Array): OrderedWordBase {
  return { sha256: orderedBlobHash(bytes), size: bytes.byteLength };
}

/**
 * The manifest's part name: a room file of version 5 or older is the Word file with this part
 * beside it. No engine reads it now: every open refuses a package that holds it.
 */
const CHECKPOINT_MANIFEST = '/ordered-checkpoint.json';

/** Whether a package holds a part under the manifest's name, in any case as OPC compares names. */
export function holdsCheckpointManifest(pkg: OoxmlPackage): boolean {
  const key = partNameKey(CHECKPOINT_MANIFEST);
  for (const name of pkg.partBytes.keys()) {
    if (partNameKey(name) === key) {
      return true;
    }
  }

  return false;
}

/**
 * Whether the media a checkpoint names by reference fits the room's base `base`, which holds none
 * of it: each is a part name in normal form that `base` does not hold, of a type the room stores
 * and the content types give it, at its own place among the file's entries.
 */
export function mediaFits(base: OoxmlPackage, media: readonly OrderedFileMedia[]): boolean {
  const taken = new Set<string>();
  for (const name of base.partBytes.keys()) {
    taken.add(partNameKey(name));
  }

  const entries = new Set<number>();
  const total = base.partBytes.size + media.length;
  for (const item of media) {
    const name = normalizePartName(item.part);
    if (!name.ok || name.partName !== item.part || referencedMediaType(item.contentType) === null) {
      return false;
    }

    if (item.entry >= total || entries.has(item.entry)) {
      return false;
    }

    // Another part's name, or a type the content types do not give it
    const key = partNameKey(item.part);
    if (taken.has(key) || resolveContentTypeOf(base, item.part) !== item.contentType) {
      return false;
    }

    taken.add(key);
    entries.add(item.entry);
  }

  return true;
}
