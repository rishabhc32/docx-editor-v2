// The room bases the tests' checkpoints name, by SHA-256, as a host stores each room's base: every
// checkpoint a test writes through `checkpointBytes` stores its base here. A room's file is a
// checkpoint: a test that starts a room from a Word file gets the first file a host writes.

import { isCheckpoint } from '../client/open-snapshot.ts';
import { openOrderedWordFile, orderedCheckpointBase } from '../client/open.ts';
import { orderedCheckpointBytes, orderedPackageMedia } from '../compose/checkpoint.ts';
import { orderedBlobHash } from '../protocol/blobs.ts';

const WORD_BASES = new Map<string, Uint8Array>();
const FILE_BASES = new WeakMap<Uint8Array, Uint8Array>();

/** Store a room's base a checkpoint names. */
export function storeWordBase(bytes: Uint8Array): void {
  WORD_BASES.set(orderedBlobHash(bytes), bytes);
}

/** A page's read of the room's base a checkpoint names, from the store. */
export async function readWordBase(sha256: string): Promise<Uint8Array> {
  const bytes = WORD_BASES.get(sha256);
  if (!bytes) {
    throw new Error(`the host holds no Word file ${sha256}`);
  }

  return bytes;
}

/** The stored room's base a room's file names, if it is a checkpoint. */
export function storedWordBase(file: Uint8Array): Uint8Array | undefined {
  return isCheckpoint(file) ? WORD_BASES.get(orderedCheckpointBase(file).sha256) : undefined;
}

/** The room's base the first open of the Word file `source` gives, stored as a host stores it. */
export function wordBaseOfFile(source: Uint8Array): Uint8Array {
  let bytes = FILE_BASES.get(source);
  if (bytes === undefined) {
    bytes = openOrderedWordFile(source, { file: 1 }).wordBase.bytes;
    FILE_BASES.set(source, bytes);
    storeWordBase(bytes);
  }

  return bytes;
}

/** A room's first file, as a host writes it from a Word file. */
export interface FirstRoomFile {
  /** The checkpoint. */
  readonly roomFile: Uint8Array;
  /** The room's base it names, stored as a host stores it. */
  readonly wordBase: Uint8Array;
  /** The pictures it names, which the room's storage holds, by SHA-256. */
  readonly media: ReadonlyMap<string, Uint8Array>;
}

const FIRST_FILES = new WeakMap<Uint8Array, Map<number, FirstRoomFile>>();

/**
 * The first file of a room made from the Word file `source`, with the room's file number `file`:
 * the checkpoint of its open, its base and its pictures. The same bytes for every call.
 */
export function firstRoomFile(source: Uint8Array, file = 1): FirstRoomFile {
  const files = FIRST_FILES.get(source) ?? new Map<number, FirstRoomFile>();
  FIRST_FILES.set(source, files);
  let first = files.get(file);
  if (first === undefined) {
    const { document, base, wordBase } = openOrderedWordFile(source, { file });
    storeWordBase(wordBase.bytes);
    first = {
      roomFile: orderedCheckpointBytes(document, base, 0),
      wordBase: wordBase.bytes,
      media: new Map(orderedPackageMedia(base).map((media) => [media.sha256, media.bytes])),
    };
    files.set(file, first);
  }

  return first;
}

/** A room's file a test gives: a checkpoint as it is, else the first file of the Word file. */
export const roomFileOf = (file: Uint8Array, number = 1): Uint8Array =>
  isCheckpoint(file) ? file : firstRoomFile(file, number).roomFile;
