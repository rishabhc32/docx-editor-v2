// Writes a room's saved item list (checkpoint version 6, design D14): the room file, every stored
// field of the document through the field table, with the Word XML its items hold as references
// into the base (the Word file the room was first opened from) or once by value, and each string
// once.

import type { OoxmlPackage } from '../../../store/package/ooxml-package.ts';
import { XML_HARD_MAX_BYTES } from '../../../store/package/xml-reader.ts';
import { orderedBlobHash } from '../protocol/blobs.ts';
import type { OrderedWordBase } from './checkpoint.ts';
import { OrderedRefusal } from './refusal.ts';
import type { OrderedFileMedia } from './resources.ts';
import { list, record, type SnapshotWriteContext } from './snapshot-codec.ts';
import { DOCUMENT, FILE_MEDIA } from './snapshot-fields.ts';
import { SnapshotNodeWriter } from './snapshot-nodes.ts';
import { sideJson } from './snapshot-side.ts';
import type { OrderedDocument, OrderedItem } from './types.ts';

/** The format a checkpoint names: the same for every version. */
export const SNAPSHOT_FORMAT = 'docx-editor.dev/ordered-checkpoint';

/** The version this engine writes. */
export const SNAPSHOT_VERSION = 6;

/** The lowest reader version that reads what this engine writes. */
const SNAPSHOT_READS = 6;

export const DOCUMENT_CODEC = record(DOCUMENT);

/** The file media of the base that a checkpoint names by reference. */
export const MEDIA_CODEC = list(record(FILE_MEDIA));

/** The fields before the body, in this order; the checksum covers the body's text. */
export interface SnapshotHeader {
  readonly format: string;
  readonly version: number;
  readonly reads: number;
  /** The Word file number the saved loaded spaces hold. */
  readonly file: number;
  /** The room's last order number the file holds: the room's log after it starts at 1. */
  readonly order: number;
  /** The room's base, whose parts the saved nodes name (`OrderedWordBase`). */
  readonly base: OrderedWordBase;
  /** SHA-256 of the body's JSON text, lower-case hex. */
  readonly sha256: string;
}

/**
 * The text of a checkpoint before its body: the header's fields in a fixed order, so a
 * reader finds the body's exact text after it.
 */
export function headerText(header: SnapshotHeader): string {
  const { format, version, reads, file, order, base, sha256 } = header;
  return (
    `{"format":${JSON.stringify(format)},"version":${version},"reads":${reads},` +
    `"file":${file},"order":${order},` +
    `"base":{"sha256":${JSON.stringify(base.sha256)},"size":${base.size}},` +
    `"sha256":${JSON.stringify(sha256)},"body":`
  );
}

/**
 * The room file of `doc`: `media` (the file media of the base), its stored fields and its side
 * state, with the room's last order number `order`. `base` is the package of the room's base
 * `wordBase` names, whose parts the saved nodes name.
 *
 * @throws OrderedRefusal `too-many-items` when it is past the engine's limit of one part (64 MiB).
 */
export function snapshotJsonBytes(
  doc: OrderedDocument,
  base: OoxmlPackage,
  media: readonly OrderedFileMedia[],
  order: number,
  wordBase: OrderedWordBase
): Uint8Array {
  const places = new Map<OrderedItem, readonly [number, number]>();
  [...doc.stories.values()].forEach((story, s) => {
    story.tree.toArray().forEach((item, k) => places.set(item, [s, k]));
  });
  const nodes = new SnapshotNodeWriter(base);
  const w: SnapshotWriteContext = {
    nodes,
    item: (item) => {
      const place = places.get(item);
      if (place === undefined) {
        throw new RangeError('A resource names an item no story holds.');
      }

      return place;
    },
  };

  // In the order the reader reads them: each string and node is written at its first use
  const body = JSON.stringify({
    media: MEDIA_CODEC.write(media, w),
    document: DOCUMENT_CODEC.write(doc, w),
    side: sideJson(doc, w),
  });
  const encoder = new TextEncoder();
  const bodyBytes = encoder.encode(body);
  const header = encoder.encode(
    headerText({
      format: SNAPSHOT_FORMAT,
      version: SNAPSHOT_VERSION,
      reads: SNAPSHOT_READS,
      file: doc.file,
      order,
      base: wordBase,
      sha256: orderedBlobHash(bodyBytes),
    })
  );
  const size = header.byteLength + bodyBytes.byteLength + 1;
  if (size > XML_HARD_MAX_BYTES) {
    throw new OrderedRefusal('too-many-items', `checkpoint over ${XML_HARD_MAX_BYTES} bytes`);
  }

  const bytes = new Uint8Array(size);
  bytes.set(header);
  bytes.set(bodyBytes, header.byteLength);
  bytes[size - 1] = 0x7d; // }
  return bytes;
}
