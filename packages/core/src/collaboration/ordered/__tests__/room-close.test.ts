// A room's close (design D14): the room cleaned and written as a checkpoint, which opens to the
// cleaned room. The room stays as it was whatever happens, so the old file and the log stay the
// truth until the host moves the room to the new file. The room here is a random session's: its
// Word file, then the log of each round.

import { afterEach, describe, expect, mock, spyOn, test } from 'bun:test';
import { unzipSync } from 'fflate';
import { applyOrderedChange } from '../change/apply.ts';
import * as compact from '../change/compact.ts';
import type { OrderedStampedChange } from '../change/types.ts';
import { closeOrderedRoom } from '../client/close.ts';
import * as open from '../client/open.ts';
import * as checkpoint from '../compose/checkpoint.ts';
import { orderedPackageBytes } from '../compose/package.ts';
import { OrderedRefusal } from '../model/refusal.ts';
import { snapshotDifference } from '../model/snapshot-compare.ts';
import * as snapshotWrite from '../model/snapshot-write.ts';
import type { OrderedDocument } from '../model/types.ts';
import { orderedBlobHash } from '../protocol/blobs.ts';
import { OrderedRoom } from '../room/room.ts';
import { suggestionsOnlyPolicy } from '../room/suggestions-only.ts';
import { mediaStore, wordMeaning } from './fold-check.ts';
import { SESSION_FILE } from './sessions/fixture.ts';
import { wordBaseOfFile } from './word-bases.ts';
import { docx, p, t } from './word-fixtures.ts';
import { runSession, type SessionResult } from './sessions/session.ts';

/** The session's log, and where each of its rounds ends. */
let session: SessionResult | undefined;
const sessionLog = (): SessionResult => (session ??= runSession(5, ['Olga', 'Ana'], 240, 3));

/** The session's Word file, under the file number its log's addresses name. */
const wordFile = () => open.openOrderedWordFile(SESSION_FILE, { file: 0 });

const BLOBS = mediaStore(wordFile().base);

const STOP = new Error('stopped');

/** The changes of one file: the log from `from` to `to`, numbered from 1 again. */
const fileLog = (from: number, to: number): OrderedStampedChange[] =>
  sessionLog()
    .log.slice(from, to)
    .map((change) => ({ ...change, n: change.n - from }));

/** A room on a document, rebuilt from its file's log. */
const roomOn = (document: OrderedDocument, log: readonly OrderedStampedChange[]): OrderedRoom =>
  new OrderedRoom({
    document,
    applyChange: applyOrderedChange,
    policy: suggestionsOnlyPolicy(),
    now: () => 0,
    log,
  });

/** The room of the first round on the Word file, as a host opens it from the file and its log. */
function firstRound() {
  const { document, base } = wordFile();
  return { room: roomOn(document, fileLog(0, sessionLog().rounds[0]!)), base };
}

/** What `run` throws, or undefined. */
function thrown(run: () => unknown): unknown {
  try {
    run();
  } catch (error) {
    return error;
  }

  return undefined;
}

afterEach(() => {
  mock.restore();
});

describe("a room's close", () => {
  test('gives the cleaned file, its checksum, its order number and its base', () => {
    const { room, base } = firstRound();
    const close = closeOrderedRoom(room, base);
    expect(close.sha256).toBe(orderedBlobHash(close.bytes));
    expect(close.order).toBe(room.order);
    expect(close.compaction.items).toBeGreaterThan(0);
    const bytes = wordBaseOfFile(SESSION_FILE);
    const wordBase = { sha256: orderedBlobHash(bytes), size: bytes.byteLength };
    expect(close.wordBase).toEqual(wordBase);
    expect(open.orderedCheckpointBase(close.bytes)).toEqual(wordBase);

    // The room is as the Word file and the log give it: the cleanup went back
    expect(snapshotDifference(firstRound().room.document, room.document)).toBeNull();
    const opened = open.openOrderedCheckpoint(close.bytes, { file: 1, wordBase: bytes });
    expect(opened.order).toBe(room.order);

    // The file opens to the cleaned room, field by field
    const cleaned = firstRound().room.document;
    compact.compactOrdered(cleaned);
    expect(snapshotDifference(cleaned, opened.document)).toBeNull();

    // The file is the room's Word file: the cleanup changes nothing a person sees
    const live = orderedPackageBytes(room.document, base, { blobs: BLOBS });
    const read = orderedPackageBytes(opened.document, opened.base, { blobs: BLOBS });
    expect(wordMeaning(read)).toEqual(wordMeaning(live));
  });

  test("the room's file and the log after it give the room the whole log gives", () => {
    const { rounds } = sessionLog();
    const whole = wordFile();
    let file = wordFile();
    let from = 0;
    for (const to of rounds) {
      const room = roomOn(file.document, fileLog(from, to));
      const { bytes } = closeOrderedRoom(room, file.base);
      file = open.openOrderedCheckpoint(bytes, { file: 1, wordBase: wordBaseOfFile(SESSION_FILE) });

      // The whole log, with the cleanup where each close ran it
      roomOn(whole.document, fileLog(from, to));
      compact.compactOrdered(whole.document);
      from = to;
    }

    expect(snapshotDifference(whole.document, file.document)).toBeNull();

    // With no cleanup at all, the same Word file
    const never = wordFile();
    roomOn(never.document, fileLog(0, from));
    expect(wordMeaning(orderedPackageBytes(file.document, file.base, { blobs: BLOBS }))).toEqual(
      wordMeaning(orderedPackageBytes(never.document, never.base, { blobs: BLOBS }))
    );
  });

  test('closes a room of a large document, and its file opens to the same document', () => {
    // A contract of 1,000 clauses: a heading, and a paragraph of three runs
    const clause = (k: number) =>
      p(t(`${k}. Clause ${k}`, '<w:b/>'), '<w:pStyle w:val="Heading1"/>') +
      p(t(`Clause ${k} binds `) + t('each party', '<w:i/>') + t(` for ${k} months.`));
    const bytes = docx(Array.from({ length: 1000 }, (_, k) => clause(k + 1)).join(''));
    const { document, base, wordBase } = open.openOrderedWordFile(bytes, { file: 1 });
    const room = roomOn(document, []);
    const close = closeOrderedRoom(room, base);
    const opened = open.openOrderedCheckpoint(close.bytes, { file: 2, wordBase: wordBase.bytes });
    expect(snapshotDifference(room.document, opened.document)).toBeNull();

    // The item list is about the size of the Word XML it came from
    const main = unzipSync(bytes)['word/document.xml']!.byteLength;
    expect(close.bytes.byteLength).toBeLessThan(main * 1.25);
  });

  test('needs the base package of an open, which names the Word file it was read from', () => {
    const { room, base } = firstRound();
    const copy = { ...base };
    expect(() => closeOrderedRoom(room, copy)).toThrow(RangeError);
    expect(snapshotDifference(firstRound().room.document, room.document)).toBeNull();
  });

  test('refuses a room whose list is past the limit of one part, and leaves the room', () => {
    spyOn(snapshotWrite, 'snapshotJsonBytes').mockImplementation(() => {
      throw new OrderedRefusal('too-many-items', 'checkpoint over 67108864 bytes');
    });
    const { room, base } = firstRound();
    const refusal = thrown(() => closeOrderedRoom(room, base));
    mock.restore();
    expect(refusal).toBeInstanceOf(OrderedRefusal);
    expect(refusal).toMatchObject({ reason: 'too-many-items' });
    expect(snapshotDifference(firstRound().room.document, room.document)).toBeNull();
  });

  /** Where a close stops. */
  const stops: readonly (readonly [string, () => void])[] = [
    [
      'before the cleanup ends',
      () => {
        const cleanup = compact.compactOrdered;
        spyOn(compact, 'compactOrdered').mockImplementation((doc) => {
          cleanup(doc);
          throw STOP;
        });
      },
    ],
    [
      'in the write, after the cleanup',
      () => {
        spyOn(checkpoint, 'orderedCheckpointBytes').mockImplementation(() => {
          throw STOP;
        });
      },
    ],
  ];
  for (const [name, stop] of stops) {
    test(`a stop ${name} leaves the room as the old file and the log give it`, () => {
      const { room, base } = firstRound();
      stop();
      expect(() => closeOrderedRoom(room, base)).toThrow(STOP);
      mock.restore();
      expect(snapshotDifference(firstRound().room.document, room.document)).toBeNull();

      // The next close gives the file a close with no stop gives
      const next = firstRound();
      expect(closeOrderedRoom(room, base).bytes).toEqual(
        closeOrderedRoom(next.room, next.base).bytes
      );
    });
  }
});
