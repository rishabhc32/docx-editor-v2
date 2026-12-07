// Opens a room checkpoint of version 6 (design D14): the item list as data, with the room's base it
// names. Every value comes from a file.

import { readOoxmlPackage, type OoxmlPackage } from '../../../store/package/ooxml-package.ts';
import { composeEveryStory } from '../compose/compose.ts';
import { recordLoadedPackage } from '../load/load.ts';
import { mediaFits, recordWordBase, wordBaseName } from '../model/checkpoint.ts';
import { recordFileMedia } from '../model/file-media.ts';
import { readSnapshotHeader, readSnapshotJson } from '../model/snapshot-read.ts';
import type { SnapshotHeader } from '../model/snapshot-write.ts';
import type { OrderedDocument } from '../model/types.ts';
import {
  normalizedRoomPackage,
  OrderedWordFileError,
  type OrderedWordFile,
  type OrderedWordFileOptions,
} from './open.ts';

/** Whether a room's file is a checkpoint: JSON text, where a Word file is a zip. */
export const isCheckpoint = (bytes: Uint8Array): boolean => bytes[0] === 0x7b; // {

/**
 * The header of a checkpoint.
 *
 * @throws OrderedWordFileError `checkpoint-format`, `checkpoint-version` or `checkpoint-content`.
 */
export function snapshotHeader(bytes: Uint8Array): SnapshotHeader {
  const read = readSnapshotHeader(bytes);
  if (!read.ok) {
    throw new OrderedWordFileError(read.reason);
  }

  return read.header;
}

/**
 * A checkpoint of version 6, with `wordBase`, the room's base it names: the base package, read by
 * the engine's bounded reader, which holds none of the media the checkpoint names by reference,
 * and the document its item list holds, checked field by field and composed once. The document
 * keeps the file number its list was loaded under (`file`), so every address stays as it
 * was; the room's own number of the file (`options.file`) moves at each close. The document's
 * `resources.fileMedia` lists the media the base names by reference.
 *
 * @throws OrderedWordFileError as `openOrderedCheckpoint` does.
 */
export function openSnapshot(
  bytes: Uint8Array,
  wordBase: Uint8Array,
  options: OrderedWordFileOptions
): OrderedWordFile {
  const header = snapshotHeader(bytes);
  const named = { bytes: wordBase, ...wordBaseName(wordBase) };
  if (named.sha256 !== header.base.sha256 || named.size !== header.base.size) {
    throw new OrderedWordFileError('checkpoint-base');
  }

  const base = basePackage(wordBase, options);
  const read = readSnapshotJson(bytes, header, base);
  if (!read.ok) {
    throw new OrderedWordFileError(read.reason);
  }

  const { document, media } = read;
  if (!mediaFits(base, media)) {
    throw new OrderedWordFileError('checkpoint-content');
  }

  recordFileMedia(document, media);
  recordLoadedPackage(document, base);
  if (!composesEveryStory(document)) {
    throw new OrderedWordFileError('checkpoint-content');
  }

  recordWordBase(base, () => named);
  return { base, document, order: header.order, wordBase: named };
}

/**
 * The base package, read by the engine's bounded reader and normalized as the open of a room's
 * file normalizes it, so these are the trees the room held.
 *
 * @throws OrderedWordFileError with the package reader's reason.
 */
function basePackage(bytes: Uint8Array, options: OrderedWordFileOptions): OoxmlPackage {
  const read = readOoxmlPackage(bytes, options.limits ?? {});
  if (!read.ok) {
    throw new OrderedWordFileError(read.reason);
  }

  return normalizedRoomPackage(read.package);
}

/**
 * Whether compose draws every story without a refusal. The check leaves the document as it was,
 * and keeps each part for the document's first compose.
 */
function composesEveryStory(doc: OrderedDocument): boolean {
  try {
    composeEveryStory(doc);
    return true;
  } catch {
    // Any failure: the list came from a file
    return false;
  }
}
