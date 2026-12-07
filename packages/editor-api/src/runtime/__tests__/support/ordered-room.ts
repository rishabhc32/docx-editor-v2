/*
Copyright (c) 2026 EigenPal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0 — see packages/editor-api/LICENSE.md.
Production use requires a commercial agreement: licensing@eigenpal.com
*/

// A room's first file, as a host writes it from a Word file: a room's file is a checkpoint.

import {
  openOrderedWordFile,
  orderedPackageMedia,
  writeOrderedCheckpoint,
} from '@docx-editor.dev/core/collaboration/ordered';

/** The first file of a room made from the Word file `source`, its base and its pictures. */
export async function firstRoomFile(source: Uint8Array) {
  const { document, base, wordBase } = openOrderedWordFile(source, { file: 1 });
  let roomFile: Uint8Array = new Uint8Array();
  await writeOrderedCheckpoint(document, base, {
    write: async (bytes) => {
      roomFile = bytes;
    },
  });
  const blobs = new Map(orderedPackageMedia(base).map((media) => [media.sha256, media.bytes]));
  return { roomFile, wordBase: wordBase.bytes, blobs };
}
