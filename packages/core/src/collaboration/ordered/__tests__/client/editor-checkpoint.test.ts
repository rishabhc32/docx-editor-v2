// A room whose file is a checkpoint (design D14), with two real editors: the room's base holds no
// picture, each page reads the file's pictures through its media reader and shows them, a copy of
// one names its hash with no upload, and the room's document saves as a whole Word file with every
// picture.

import { afterEach, describe, expect, test } from 'bun:test';
import { readOoxmlPackage } from '../../../../store/package/ooxml-package.ts';
import type { OrderedMediaUploader } from '../../client/media-uploads.ts';
import { closeOrderedRoom } from '../../client/close.ts';
import {
  openOrderedCheckpoint,
  openOrderedWordFile,
  orderedCheckpointBase,
} from '../../client/open.ts';
import { orderedPackageMedia, writeOrderedCheckpoint } from '../../compose/checkpoint.ts';
import { orderedPackageBytes, writeOrderedPackage } from '../../compose/package.ts';
import { isFileMediaHash } from '../../model/file-media.ts';
import { orderedBlobHash } from '../../protocol/blobs.ts';
import { docx, MATRIX_EXTRAS, p, pictureRun, RED_PNG, t } from '../word-fixtures.ts';
import { OBJECT_SOURCE, WORKBOOK } from './paste-objects-harness.ts';
import {
  caretAt,
  closeAll,
  decodePort,
  editorXml,
  join,
  listXml,
  localRoom,
  ORGANISER,
  PARTY,
  roomMedia,
  sameAsRoom,
  settle,
  storiesOf,
  surface,
  type Person,
} from './editor-harness.ts';
import { testPerson } from '../test-persons.ts';
import { readWordBase, wordBaseOfFile } from '../word-bases.ts';

afterEach(closeAll);

const RED_HASH = orderedBlobHash(RED_PNG);
const RED_PART = '/word/media/red.png';

/** A picture a person adds: a GIF of one pixel. */
const GIF = Uint8Array.from(atob('R0lGODlhAQABAIAAAAAAAP///yH5BAEAAAAALAAAAAABAAEAAAIBRAA7'), (c) =>
  c.charCodeAt(0)
);
const GIF_HASH = orderedBlobHash(GIF);

/** A picture of the file between two words, and a plain paragraph. */
const SOURCE = docx(
  p(t('Alpha ') + pictureRun(5) + t(' Omega')) + p(t('Plain words.')),
  MATRIX_EXTRAS
);

/** The bytes a streaming writer writes. */
async function collected(
  run: (write: (chunk: Uint8Array) => Promise<void>) => Promise<void>
): Promise<Uint8Array> {
  const chunks: Uint8Array[] = [];
  await run(async (chunk) => {
    chunks.push(chunk);
  });
  return new Uint8Array(Buffer.concat(chunks));
}

/** A page's reads of the room's base and of each picture, counted; pictures from `storage`. */
function countedReads(storage: (sha256: string) => Uint8Array | undefined) {
  const baseReads: Uint8Array[] = [];
  const mediaReads: string[] = [];
  const reads = {
    wordBase: async (sha256: string) => {
      const bytes = await readWordBase(sha256);
      baseReads.push(bytes);
      return bytes;
    },
    media: async (_location: string, sha256: string) => {
      mediaReads.push(sha256);
      return storage(sha256) ?? new Uint8Array();
    },
  };
  return { reads, baseReads, mediaReads };
}

/**
 * A room made from the Word file as a host makes it: the file's media moved into the storage
 * once, the room's base stored, then the first checkpoint. Every upload and every page's read of
 * the base and of a picture is counted. With `roomBlobs` false, the room server holds no media:
 * only the pages read them.
 */
async function checkpointRoom(source = SOURCE, roomBlobs = true) {
  const word = openOrderedWordFile(source, { file: 1 });
  const stored = new Map(orderedPackageMedia(word.base).map((m) => [m.sha256, m.bytes]));
  const checkpoint = await collected((write) =>
    writeOrderedCheckpoint(word.document, word.base, { write })
  );
  const r = localRoom(checkpoint, {
    ...(roomBlobs ? { blobs: stored } : {}),
    wordBase: word.wordBase.bytes,
  });
  const { reads, baseReads, mediaReads } = countedReads(
    (sha256) => stored.get(sha256) ?? r.blob(sha256)
  );
  const uploads: string[] = [];
  const counted = (author: string, login: typeof ORGANISER): OrderedMediaUploader => {
    const upload = r.uploader({ person: testPerson(author), ...login });
    return async (blob) => {
      uploads.push(blob.sha256);
      return upload(blob);
    };
  };
  const olive = await join(r, 'Olive', {
    mode: 'edit',
    login: ORGANISER,
    wordFile: checkpoint,
    upload: counted('Olive', ORGANISER),
    imageDecodePort: decodePort(),
    ...reads,
  });
  const ben = await join(r, 'Ben', {
    login: PARTY,
    wordFile: checkpoint,
    upload: counted('Ben', PARTY),
    ...reads,
  });
  return { r, olive, ben, uploads, checkpoint, word, baseReads, mediaReads };
}

/** The hashes of the media parts of a package, or of the person's editor package. */
function mediaHashes(bytes: Uint8Array | null, person?: Person): string[] {
  const pkg = person ? surface(person).session.currentPackage() : readPackage(bytes);
  return [...pkg.partBytes]
    .filter(([name]) => name.startsWith('/word/media/'))
    .map(([, data]) => orderedBlobHash(data))
    .sort();
}

/** The media parts of the person's editor package that hold the red picture. */
function redParts(bytes: Uint8Array | null, person?: Person): string[] {
  const pkg = person ? surface(person).session.currentPackage() : readPackage(bytes);
  return [...pkg.partBytes]
    .filter(([name, data]) => name.startsWith('/word/media/') && orderedBlobHash(data) === RED_HASH)
    .map(([name]) => name);
}

function readPackage(bytes: Uint8Array | null) {
  const read = readOoxmlPackage(bytes ?? new Uint8Array(), {});
  if (!read.ok) throw new Error(read.reason);
  return read.package;
}

/** The drawings of Word XML, with or without attributes. */
const drawings = (xml: string) => xml.match(/<w:drawing[\s>]/g)?.length ?? 0;

/** Copy the first paragraph's picture in a person's editor, and paste it into the second. */
async function copyPicture(person: Person): Promise<void> {
  caretAt(person, 0, 6, 7);
  const { text, html } = surface(person).copyFlavours();
  caretAt(person, 1, 0);
  expect(surface(person).pasteRich(text, html)).toBe(true);
  await settle(24);
}

describe('a room whose file is a checkpoint', () => {
  test("the room's base holds every entry of the Word file but its pictures", async () => {
    const { checkpoint, word, baseReads, mediaReads } = await checkpointRoom();
    const { sha256, size } = word.wordBase;
    expect(orderedCheckpointBase(checkpoint)).toEqual({ sha256, size });
    const upload = readPackage(SOURCE).partBytes;
    expect(upload.has(RED_PART)).toBe(true);
    expect(baseReads).toHaveLength(2);
    for (const bytes of baseReads) {
      expect(orderedBlobHash(bytes)).toBe(sha256);
      const entries = readPackage(bytes).partBytes;
      expect([...entries.keys()]).toEqual([...upload.keys()].filter((name) => name !== RED_PART));
      for (const [name, data] of entries) {
        expect(Buffer.compare(data, upload.get(name) ?? new Uint8Array())).toBe(0);
      }
    }

    // So each page reads the picture once, from the storage
    expect(mediaReads).toEqual([RED_HASH, RED_HASH]);
  });

  test("every page reads the file's picture and shows it, from its first document on", async () => {
    const { r, olive, ben, uploads, checkpoint } = await checkpointRoom();
    const opened = openOrderedCheckpoint(checkpoint, { file: 1, wordBase: wordBaseOfFile(SOURCE) });
    expect([...opened.base.partBytes.keys()]).not.toContain(RED_PART);
    for (const person of [olive, ben]) {
      expect(redParts(person.handle.document)).toEqual([RED_PART]);
      expect(redParts(null, person)).toEqual([RED_PART]);
      expect(drawings(editorXml(person))).toBe(1);
      expect(person.refusals).toEqual([]);
      expect(sameAsRoom(person, r)).toBe(true);
    }

    expect(uploads).toEqual([]);
  });

  test('a copy of the picture names its hash with no upload, and the room saves it whole', async () => {
    const { r, olive, ben, uploads, checkpoint } = await checkpointRoom();
    await copyPicture(ben);
    expect(ben.refusals).toEqual([]);
    expect(uploads).toEqual([]);
    expect(JSON.stringify(r.room.joinSnapshot(0))).toContain(RED_HASH);
    for (const person of [olive, ben]) {
      expect(sameAsRoom(person, r)).toBe(true);
      expect(drawings(listXml(person))).toBe(2);
      expect(redParts(null, person)).toHaveLength(2);
    }

    // The room's close: a real Word file with every picture, read from the storage
    const base = openOrderedCheckpoint(checkpoint, {
      file: 1,
      wordBase: wordBaseOfFile(SOURCE),
    }).base;
    const reads: string[] = [];
    const saved = await collected((write) =>
      writeOrderedPackage(r.room.document, base, {
        media: async (sha256) => {
          reads.push(sha256);
          return r.blob(sha256) ?? new Uint8Array();
        },
        write,
      })
    );
    expect(reads).toEqual([RED_HASH, RED_HASH]);
    expect(Buffer.compare(saved, orderedPackageBytes(r.room.document, base, roomMedia(r)))).toBe(0);
    expect(redParts(saved)).toHaveLength(2);
    const reopened = openOrderedWordFile(saved, { file: 2 });
    expect(drawings(storiesOf(reopened.document).join(''))).toBe(2);
  });

  test("the room counts the file's picture as stored when its server holds no media", async () => {
    const { r, olive, ben, uploads } = await checkpointRoom(SOURCE, false);
    expect(r.blob(RED_HASH)).toBeUndefined();
    expect(isFileMediaHash(r.room.document, RED_HASH)).toBe(true);
    await copyPicture(ben);
    expect(ben.refusals).toEqual([]);
    expect(uploads).toEqual([]);
    for (const person of [olive, ben]) {
      expect(sameAsRoom(person, r)).toBe(true);
      expect(drawings(listXml(person))).toBe(2);
    }
  });

  test('across a close, a reopen and a reconnect, each page reads each picture once, from the storage', async () => {
    const { r, olive, word, checkpoint } = await checkpointRoom();
    caretAt(olive, 1, 0);
    const added = await olive.editor.executeImageCommand({
      type: 'insertImage',
      data: GIF,
      mime: 'image/gif',
      widthPoints: 24,
      heightPoints: 24,
    });
    expect(added.ok).toBe(true);
    await settle(16);
    expect(r.blob(GIF_HASH)).toEqual(GIF);

    // The host's close, with the base its room server opened the room's file with
    const { base } = openOrderedCheckpoint(checkpoint, { file: 1, wordBase: word.wordBase.bytes });
    const closed = closeOrderedRoom(r.room, base);
    const { sha256, size } = word.wordBase;
    expect(closed.wordBase).toEqual({ sha256, size });
    r.reloadAll('file');
    await settle();
    closeAll();

    // The storage keeps the file's picture, stored at the room's start, and the added one
    const storage = new Map([RED_HASH, GIF_HASH].map((hash) => [hash, r.blob(hash)!]));
    const next = localRoom(closed.bytes, { file: 2, blobs: storage });
    const { reads, baseReads, mediaReads } = countedReads((hash) => storage.get(hash));
    const ana = await join(next, 'Ana', {
      mode: 'edit',
      login: ORGANISER,
      wordFile: closed.bytes,
      ...reads,
    });
    const ben = await join(next, 'Ben', { login: PARTY, wordFile: closed.bytes, ...reads });
    expect(baseReads.map((bytes) => orderedBlobHash(bytes))).toEqual([sha256, sha256]);
    expect(baseReads.map((bytes) => mediaHashes(bytes))).toEqual([[], []]);
    const both = [GIF_HASH, RED_HASH].sort();
    expect([...mediaReads].sort()).toEqual([...both, ...both].sort());
    for (const person of [ana, ben]) {
      expect(mediaHashes(null, person)).toEqual(both);
      expect(drawings(editorXml(person))).toBe(2);
      expect(person.refusals).toEqual([]);
      expect(sameAsRoom(person, next)).toBe(true);
    }

    // A page that reconnects holds its pictures: it reads none again
    next.disconnect(ben.handle.session.namespace);
    await settle();
    caretAt(ana, 1, 0);
    ana.editor.exec({ type: 'insertText', text: 'Back ' });
    await settle(16);
    ben.handle.session.reconnect();
    await settle(24);
    expect(mediaReads).toHaveLength(4);
    expect(sameAsRoom(ben, next)).toBe(true);

    // The export reads each picture once, from the storage
    const reopened = openOrderedCheckpoint(closed.bytes, {
      file: 2,
      wordBase: word.wordBase.bytes,
    });
    const exportReads: string[] = [];
    const saved = await collected((write) =>
      writeOrderedPackage(next.room.document, reopened.base, {
        media: async (hash) => {
          exportReads.push(hash);
          return storage.get(hash) ?? new Uint8Array();
        },
        write,
      })
    );
    expect(exportReads.sort()).toEqual(both);
    expect(mediaHashes(saved)).toEqual(both);
    expect(drawings(storiesOf(openOrderedWordFile(saved, { file: 3 }).document).join(''))).toBe(2);
  });

  test("a chart's copy names its workbook's hash with no upload", async () => {
    const { r, olive, ben, uploads } = await checkpointRoom(OBJECT_SOURCE);
    const workbook = orderedBlobHash(WORKBOOK);
    caretAt(olive, 0, 0, 'Chart \uFFFC here.'.length);
    const { text, html } = surface(olive).copyFlavours();
    caretAt(olive, 2, 0);
    expect(surface(olive).pasteRich(text, html)).toBe(true);
    await settle(24);
    expect(olive.refusals).toEqual([]);
    expect(uploads).toEqual([]);
    expect(JSON.stringify(r.room.joinSnapshot(0))).toContain(workbook);
    for (const person of [olive, ben]) {
      expect(sameAsRoom(person, r)).toBe(true);
      expect(listXml(person).match(/<c:chart /g)).toHaveLength(2);
    }
  });

  test('a page whose read fails reports it by name, keeps the picture, and shows it after a rejoin', async () => {
    const { r, olive, checkpoint } = await checkpointRoom();
    let down = true;
    const cara = await join(r, 'Cara', {
      login: PARTY,
      wordFile: checkpoint,
      media: async (_location, sha256) => {
        if (down) {
          throw new Error('storage is down');
        }

        return r.blob(sha256) ?? new Uint8Array();
      },
    });
    expect(cara.refusals.map((x) => [x.reason, x.detail])).toEqual([['missing-blob', RED_HASH]]);
    expect(redParts(null, cara)).toEqual([]);
    expect(drawings(editorXml(cara))).toBe(1);

    // Edits go on around the picture, which stays in the room's document
    caretAt(cara, 1, 0);
    cara.editor.exec({ type: 'insertText', text: 'New ' });
    await settle(16);
    for (const person of [olive, cara]) {
      expect(sameAsRoom(person, r)).toBe(true);
      expect(drawings(listXml(person))).toBe(1);
    }

    // The storage is back: a rejoin reads the picture again, and the page shows it
    down = false;
    cara.handle.session.reconnect();
    await settle(24);
    expect(cara.refusals).toHaveLength(1);
    expect(redParts(null, cara)).toEqual([RED_PART]);
    expect(sameAsRoom(cara, r)).toBe(true);
  });
});
