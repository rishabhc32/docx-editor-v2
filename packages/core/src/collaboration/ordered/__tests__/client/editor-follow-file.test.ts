// A client follows its room to the room's next file (design D14), with real editors around one
// ordered room. A close keeps the room's base and every address of its file, and its
// `lastCounters` hold what the room ordered: the session opens the next file, applies the
// person's changes the room did not order again, drops what the room would refuse, says so in
// `onFileFollowed`, and sends the rest. A decision waits for the person's earlier changes, so
// the counters tell exactly what the room answered.

import { afterEach, describe, expect, test } from 'bun:test';
import type { OrderedFileFollowed } from '../../client/follow.ts';
import { defaultOrderedSchedule } from '../../client/link.ts';
import type { OrderedLocalRoom } from '../../client/local-room.ts';
import type { OrderedMediaUploader } from '../../client/media-uploads.ts';
import type { OrderedTransport } from '../../client/transport.ts';
import { orderedBlobHash } from '../../protocol/blobs.ts';
import { decodeOrderedServerMessage, encodeOrderedServerMessage } from '../../protocol/codec.ts';
import {
  ORDERED_PROTOCOL_VERSION,
  type OrderedServerMessage,
  type OrderedWelcomeMessage,
} from '../../protocol/messages.ts';
import {
  caretAt,
  closeAll,
  decodePort,
  drain,
  editorTexts,
  FILE,
  join,
  localRoom,
  ORGANISER,
  PARTY,
  sameAsRoom,
  screenFollowsList,
  settle,
  surface,
  type Person,
} from './editor-harness.ts';
import { testPerson } from '../test-persons.ts';
import { docx, p, t } from '../word-fixtures.ts';

afterEach(closeAll);

/** A picture a person adds: a GIF of one pixel. */
const GIF = Uint8Array.from(atob('R0lGODlhAQABAIAAAAAAAP///yH5BAEAAAAALAAAAAABAAEAAAIBRAA7'), (c) =>
  c.charCodeAt(0)
);
const GIF_HASH = orderedBlobHash(GIF);

/** Another picture: the same GIF with another white. */
const GIF_2 = GIF.map((byte, k) => (k === 16 ? 0xfe : byte));

interface Member extends Person {
  /** What each follow to a next file did. */
  readonly follows: OrderedFileFollowed[];
}

/** The room's file where `welcome` names it, as the host reads it. */
function roomFileOf(room: OrderedLocalRoom, location: string): Uint8Array {
  const bytes = room.roomFile(location);
  if (!bytes) {
    throw new Error(`the room holds no file at ${location}`);
  }

  return bytes;
}

/** A person whose host reads the room's files where `welcome` names them. */
async function member(
  room: OrderedLocalRoom,
  name: string,
  options: Parameters<typeof join>[2] = {}
): Promise<Member> {
  const follows: OrderedFileFollowed[] = [];
  const person = await join(room, name, {
    roomFile: async (location) => roomFileOf(room, location),
    ...options,
    onFileFollowed: (result) => follows.push(result),
  });
  return { ...person, follows };
}

/** A read of the room's files whose first read after `hold()` waits until `release()`. */
function heldReads(room: OrderedLocalRoom) {
  let held = false;
  let release = (): void => {};
  return {
    hold: () => {
      held = true;
    },
    release: () => release(),
    roomFile: async (location: string): Promise<Uint8Array> => {
      if (held) {
        held = false;
        await new Promise<void>((resolve) => {
          release = resolve;
        });
      }

      return roomFileOf(room, location);
    },
  };
}

/** A follow that took every carried change as it was. */
const followed = (file: number, kept: string[] = []): OrderedFileFollowed => ({
  file,
  answered: [],
  kept,
  dropped: [],
});

function converged(room: OrderedLocalRoom, ...people: Person[]): void {
  for (const person of people) {
    expect({
      who: person.name,
      refusals: person.refusals,
      status: person.handle.session.status(),
      room: sameAsRoom(person, room),
      screen: screenFollowsList(person),
    }).toEqual({ who: person.name, refusals: [], status: 'ready', room: true, screen: true });
  }
}

/** One keystroke at the end of a paragraph: one change. */
async function key(person: Person, paragraph: number, text: string): Promise<void> {
  const length = editorTexts(person)[paragraph]?.length ?? 0;
  caretAt(person, paragraph, length);
  surface(person).insertPlainText(text);
  await settle(2);
}

/** The person connects again now. */
async function rejoin(person: Person): Promise<void> {
  person.handle.session.reconnect();
  await settle();
}

/**
 * A person whose link dropped before the close comes back: the room says it moved to its next
 * file (`reload` with `file`), and the page joins that file.
 */
async function comeBack(person: Person): Promise<void> {
  await rejoin(person);
  expect(person.handle.session.statusSnapshot().reason?.code).toBe('room-generation-changed');
  await rejoin(person);
}

const unsentIds = (person: Person): string[] =>
  person.handle.session.unsentChanges().map((change) => change.id);

/**
 * A transport whose `welcome` frames go through `edit`, counted from 1: it gives the message to
 * deliver in their place. A `reload` drops the connection after it, as a room's does.
 */
function editWelcomes(
  inner: OrderedTransport,
  edit: (welcome: OrderedWelcomeMessage, count: number) => OrderedServerMessage
): OrderedTransport {
  let welcomes = 0;
  return {
    connect: (events) => {
      const connection = inner.connect({
        open: () => events.open(),
        close: (reason) => events.close(reason),
        message: (frame) => {
          const read = decodeOrderedServerMessage(frame);
          if (!read.ok || read.value.type !== 'welcome') {
            events.message(frame);
            return;
          }

          const edited = edit(read.value, ++welcomes);
          events.message(encodeOrderedServerMessage(edited));
          if (edited.type === 'reload') {
            connection.close();
            events.close(`reload ${edited.reason}`);
          }
        },
      });
      return connection;
    },
  };
}

const ANA = { person: testPerson('Ana'), ...PARTY };

const pendingOf = (room: OrderedLocalRoom, author: string): string[] =>
  [...room.room.document.suggestions.values()]
    .filter((s) => s.status === 'pending' && s.attribution.author === author)
    .map((s) => s.id);

describe('a page follows its room to the next file', () => {
  test('changes made while the link was down, or while the file changes, go to the next file', async () => {
    const room = localRoom();
    const ana = await member(room, 'Ana');
    const ben = await member(room, 'Ben');
    await key(ben, 1, ' Ben.');
    room.disconnect(ana.handle.session.namespace);
    await settle();
    await key(ana, 0, ' Offline.');
    const offline = unsentIds(ana);
    expect(offline).toHaveLength(1);

    room.closeFile();
    await settle();
    expect(ben.handle.session.status()).toBe('disconnected');
    expect(ben.handle.session.statusSnapshot().reason?.code).toBe('room-generation-changed');

    // Ben types while his page loads the next file: the change waits for it
    await key(ben, 2, ' During.');
    const during = unsentIds(ben);
    await rejoin(ben);

    // Ana comes back with the old file: the room says it moved, and she joins its next file
    await comeBack(ana);

    expect(ana.follows).toEqual([followed(2, offline)]);
    expect(ben.follows).toEqual([followed(2, during)]);
    converged(room, ana, ben);
    expect(editorTexts(ben)).toEqual([
      'The fee is 100 USD. Offline.',
      'Due in 30 days. Ben.',
      'Signed here. During.',
    ]);
  });

  test('a change that reached the room after its close is sent again, and ordered once', async () => {
    const queue: Array<() => void> = [];
    let held = false;
    const room = localRoom(FILE, {
      deliver: (run) => (held ? queue.push(run) : queueMicrotask(run)),
    });
    const ana = await member(room, 'Ana');
    held = true;
    await key(ana, 0, ' Late.');
    const late = unsentIds(ana);
    room.closeFile();
    held = false;
    await drain(queue);
    await settle();
    await rejoin(ana);

    expect(ana.follows).toEqual([followed(2, late)]);
    converged(room, ana);
    expect(editorTexts(ana)[0]).toBe('The fee is 100 USD. Late.');
  });

  test('a change the room ordered before the close, whose answer was lost, is not sent again', async () => {
    const queue: Array<() => void> = [];
    let held = false;
    const room = localRoom(FILE, {
      deliver: (run) => (held ? queue.push(run) : queueMicrotask(run)),
    });
    const ana = await member(room, 'Ana');
    held = true;
    await key(ana, 0, ' Ordered.');
    const ordered = unsentIds(ana);

    // The room takes the change, and the link drops before its answers arrive
    while (room.room.order === 0 && queue.length > 0) {
      queue.shift()?.();
    }

    expect(room.room.order).toBe(1);
    room.disconnect(ana.handle.session.namespace);
    held = false;
    await drain(queue);
    await settle();
    expect(unsentIds(ana)).toEqual(ordered);

    room.closeFile();
    await rejoin(ana);
    await settle();
    expect(ana.follows).toEqual([{ ...followed(2), answered: ordered }]);
    converged(room, ana);
    expect(editorTexts(ana)[0]).toBe('The fee is 100 USD. Ordered.');
  });

  test('a decision waits for the picture before it, which the next file takes and stores again', async () => {
    const room = localRoom();

    // The organiser's first upload never answers: the picture's change waits for it
    const login = { person: testPerson('Olive'), ...ORGANISER };
    const store = room.uploader(login);
    let calls = 0;
    const upload: OrderedMediaUploader = async (blob) =>
      ++calls === 1 ? new Promise(() => {}) : store(blob);
    const olive = await member(room, 'Olive', {
      mode: 'edit',
      login: ORGANISER,
      upload,
      imageDecodePort: decodePort(),
    });
    const ben = await member(room, 'Ben', { login: PARTY });
    await key(ben, 1, ' Ben.');
    await settle();

    caretAt(olive, 0, 0);
    const added = await olive.editor.executeImageCommand({
      type: 'insertImage',
      data: GIF,
      mime: 'image/gif',
      widthPoints: 24,
      heightPoints: 24,
    });
    expect(added.ok).toBe(true);
    await settle();
    surface(olive).insertPlainText('Z');
    await settle();
    const waiting = unsentIds(olive);
    expect(waiting).toHaveLength(2);

    // The decision does not pass the picture: the room has not ordered it
    const decision = olive.handle.session.requestDecision(
      pendingOf(room, 'Ben')[0] ?? '',
      'accepted'
    );
    expect(decision).not.toBeNull();
    await settle();
    expect(olive.handle.session.unsentDecisions()).toEqual([decision ?? '']);
    expect(room.room.order).toBe(1);
    expect(pendingOf(room, 'Ben')).toHaveLength(1);

    room.closeFile();
    expect(room.blob(GIF_HASH)).toBeUndefined();
    await settle();
    await rejoin(olive);
    await rejoin(ben);
    await settle(16);

    expect(olive.follows).toEqual([
      { ...followed(2, waiting), dropped: [{ id: decision ?? '', reason: 'decision-in-flight' }] },
    ]);
    expect(room.blob(GIF_HASH)).toEqual(GIF);
    converged(room, olive, ben);
    expect(editorTexts(ben)[0]).toBe('Z\uFFFCThe fee is 100 USD.');
    expect(pendingOf(room, 'Ben')).toHaveLength(1);
  });

  test('a decision held behind a picture goes once the picture is stored', async () => {
    const room = localRoom();
    const login = { person: testPerson('Olive'), ...ORGANISER };
    const store = room.uploader(login);
    let release = (): void => {};
    const upload: OrderedMediaUploader = async (blob) => {
      await new Promise<void>((resolve) => {
        release = resolve;
      });
      return store(blob);
    };
    const olive = await member(room, 'Olive', {
      mode: 'edit',
      login: ORGANISER,
      upload,
      imageDecodePort: decodePort(),
    });
    const ben = await member(room, 'Ben', { login: PARTY });
    await key(ben, 1, ' Ben.');
    await settle();
    caretAt(olive, 0, 0);
    const added = await olive.editor.executeImageCommand({
      type: 'insertImage',
      data: GIF,
      mime: 'image/gif',
      widthPoints: 24,
      heightPoints: 24,
    });
    expect(added.ok).toBe(true);
    await settle();
    const decision = olive.handle.session.requestDecision(
      pendingOf(room, 'Ben')[0] ?? '',
      'accepted'
    );
    await settle();
    expect(olive.handle.session.unsentDecisions()).toEqual([decision ?? '']);
    expect(pendingOf(room, 'Ben')).toHaveLength(1);

    // The picture is stored: its change goes, then the decision
    release();
    await settle(16);
    expect(olive.handle.session.unsentDecisions()).toEqual([]);
    expect(pendingOf(room, 'Ben')).toEqual([]);
    expect(room.room.joinSnapshot(1).map(({ kind }) => kind)).toEqual(['insert-object', 'decide']);
    converged(room, olive, ben);
  });

  test('an undo of an edit made before the close is dropped by name; the edit stays', async () => {
    const room = localRoom();
    const olive = await member(room, 'Olive', { mode: 'edit', login: ORGANISER });
    caretAt(olive, 0, 0);
    surface(olive).insertPlainText('X');
    await settle();
    expect(editorTexts(olive)[0]).toBe('XThe fee is 100 USD.');

    room.disconnect(olive.handle.session.namespace);
    await settle();
    surface(olive).undo();
    await settle();
    const [undo] = unsentIds(olive);
    expect(editorTexts(olive)[0]).toBe('The fee is 100 USD.');

    room.closeFile();
    await comeBack(olive);
    expect(olive.follows).toEqual([
      { ...followed(2), dropped: [{ id: undo ?? '', reason: 'other-file' }] },
    ]);
    converged(room, olive);
    expect(editorTexts(olive)[0]).toBe('XThe fee is 100 USD.');
    expect(olive.handle.session.canUndo()).toBe(false);
  });

  test('typing in words the close removed is dropped, with the typing that needs it', async () => {
    const room = localRoom();
    const olive = await member(room, 'Olive', { mode: 'edit', login: ORGANISER });
    const ana = await member(room, 'Ana');
    const ben = await member(room, 'Ben');
    await key(ben, 0, ' Gone.');
    await settle();

    // Ana types in Ben's words offline; the organiser rejects them, and the close removes them
    room.disconnect(ana.handle.session.namespace);
    await settle();
    caretAt(ana, 0, 'The fee is 100 USD. Go'.length);
    surface(ana).insertPlainText('n');
    await settle(2);
    surface(ana).insertPlainText('e');
    await settle(2);
    const typed = unsentIds(ana);
    expect(typed).toHaveLength(2);
    olive.handle.session.requestDecision(pendingOf(room, 'Ben')[0] ?? '', 'rejected');
    await settle();

    room.closeFile();
    await settle();
    await rejoin(olive);
    await rejoin(ben);
    await comeBack(ana);
    expect(ana.follows).toEqual([
      { ...followed(2), dropped: typed.map((id) => ({ id, reason: 'unknown-address' })) },
    ]);
    converged(room, olive, ana, ben);
    expect(editorTexts(ana)[0]).toBe('The fee is 100 USD.');
  });

  test('a decision the room did not answer before its close is reported, not sent again', async () => {
    const queue: Array<() => void> = [];
    let held = false;
    const room = localRoom(FILE, {
      deliver: (run) => (held ? queue.push(run) : queueMicrotask(run)),
    });
    const olive = await member(room, 'Olive', { mode: 'edit', login: ORGANISER });
    const ben = await member(room, 'Ben');
    await key(ben, 0, ' Ben.');
    await settle();

    held = true;
    const decision = olive.handle.session.requestDecision(
      pendingOf(room, 'Ben')[0] ?? '',
      'accepted'
    );
    room.closeFile();
    held = false;
    await drain(queue);
    await settle();

    // No decision goes while the page follows the room
    expect(
      olive.handle.session.requestDecision(pendingOf(room, 'Ben')[0] ?? '', 'accepted')
    ).toBeNull();
    await rejoin(olive);
    await rejoin(ben);
    expect(olive.follows).toEqual([
      { ...followed(2), dropped: [{ id: decision ?? '', reason: 'decision-in-flight' }] },
    ]);
    expect(pendingOf(room, 'Ben')).toHaveLength(1);
    converged(room, olive, ben);
  });

  test('a page that followed reconnects to its file, and follows the next close', async () => {
    const room = localRoom();
    const ana = await member(room, 'Ana');
    const ben = await member(room, 'Ben');
    await key(ana, 0, ' One.');
    room.closeFile();
    await settle();
    await rejoin(ana);
    await rejoin(ben);
    converged(room, ana, ben);

    room.disconnect();
    await settle();
    await key(ana, 0, ' Two.');
    await rejoin(ana);
    await rejoin(ben);
    await key(ben, 1, ' Three.');
    await settle();
    converged(room, ana, ben);

    room.closeFile();
    await settle();
    await key(ana, 2, ' Four.');
    const four = unsentIds(ana);
    await rejoin(ana);
    await rejoin(ben);
    expect(ana.follows).toEqual([followed(2), followed(3, four)]);
    converged(room, ana, ben);
    expect(editorTexts(ben)).toEqual([
      'The fee is 100 USD. One. Two.',
      'Due in 30 days. Three.',
      'Signed here. Four.',
    ]);
  });

  test('a reload before the first welcome leaves a page that sends its changes', async () => {
    const room = localRoom();

    // The room says to load again in place of the first welcome: the link joins again by itself
    const transport = editWelcomes(room.transport(ANA), (welcome, count) =>
      count === 1 ? { v: ORDERED_PROTOCOL_VERSION, type: 'reload', reason: 'file' } : welcome
    );
    const ana = await member(room, 'Ana', { transport, schedule: defaultOrderedSchedule() });
    await key(ana, 0, ' Sent.');
    await settle();
    expect(ana.follows).toEqual([]);
    converged(room, ana);
    expect(room.room.order).toBe(1);
  });

  test("a drop during the next file's catch-up still reports the follow and sends", async () => {
    const room = localRoom();

    // The next file's welcome holds none of its changes: the copy has not caught up
    const transport = editWelcomes(room.transport(ANA), (welcome, count) =>
      count === 2 ? { ...welcome, changes: [] } : welcome
    );
    const ana = await member(room, 'Ana', { transport });
    const ben = await member(room, 'Ben');
    room.disconnect(ana.handle.session.namespace);
    await settle();
    await key(ana, 0, ' Offline.');
    const offline = unsentIds(ana);
    room.closeFile();
    await settle();
    await rejoin(ben);
    await key(ben, 1, ' After.');
    await settle();
    await rejoin(ana);
    expect(ana.follows).toEqual([]);

    // The link drops before the rest of the catch-up: the rejoin settles the follow
    room.disconnect(ana.handle.session.namespace);
    await settle();
    await rejoin(ana);
    expect(ana.follows).toEqual([followed(2, offline)]);
    converged(room, ana, ben);
  });

  test('a page the room closes again during a follow reports each follow once', async () => {
    const room = localRoom();

    // The next file's welcome holds none of its changes: the copy has not caught up
    const transport = editWelcomes(room.transport(ANA), (welcome, count) =>
      count === 2 ? { ...welcome, changes: [] } : welcome
    );
    const ana = await member(room, 'Ana', { transport });
    const ben = await member(room, 'Ben');
    room.disconnect(ana.handle.session.namespace);
    await settle();
    await key(ana, 0, ' Offline.');
    const offline = unsentIds(ana);
    room.closeFile();
    await settle();
    await rejoin(ben);
    await key(ben, 1, ' After.');
    await settle();
    await rejoin(ana);
    expect(ana.follows).toEqual([]);

    // The room closes again before the copy caught up
    room.closeFile();
    await settle();
    await rejoin(ana);
    await rejoin(ben);
    expect(ana.follows).toEqual([followed(2, offline), followed(3, offline)]);
    converged(room, ana, ben);
  });

  test('a room behind the save the page heard ends the session, as before', async () => {
    const room = localRoom();
    const ana = await member(room, 'Ana');
    await key(ana, 0, ' Saved.');
    await settle();
    expect(room.saved).toBe(1);
    room.restart(0);
    await settle();
    await comeBack(ana);
    expect(ana.handle.session.status()).toBe('error');
    expect(ana.handle.session.statusSnapshot().reason?.code).toBe('room-generation-changed');
    expect(ana.follows).toEqual([]);
  });

  test('a takeover or a slow read is a reconnect to the same file', async () => {
    const room = localRoom();
    const ana = await member(room, 'Ana');
    const ben = await member(room, 'Ben');
    for (const [reason, code] of [
      ['writer', 'room-generation-changed'],
      ['slow', 'transport'],
    ] as const) {
      room.reloadAll(reason);
      await settle();
      expect(ana.handle.session.statusSnapshot().reason?.code).toBe(code);
      await key(ana, 0, ` ${reason}.`);
      await rejoin(ana);
      await rejoin(ben);
      converged(room, ana, ben);
    }

    expect(ana.follows).toEqual([]);
    expect(editorTexts(ben)[0]).toBe('The fee is 100 USD. writer. slow.');
  });

  test('a next file made from another Word file takes none of the changes', async () => {
    const first = localRoom();
    const other = localRoom(docx(p(t('Another file.'))), { file: 2 });
    let room = first;
    const follows: OrderedFileFollowed[] = [];
    const ana = await join(first, 'Ana', {
      transport: { connect: (events) => room.transport(ANA).connect(events) },
      roomFile: async (location) => room.roomFile(location) ?? new Uint8Array(),
      onFileFollowed: (result) => follows.push(result),
    });
    first.disconnect();
    await settle();
    await key(ana, 0, ' Lost.');
    const lost = unsentIds(ana);
    room = other;
    await rejoin(ana);
    expect(follows).toEqual([
      { ...followed(2), dropped: lost.map((id) => ({ id, reason: 'other-file' })) },
    ]);
    converged(other, ana);
    expect(editorTexts(ana)).toEqual(['Another file.']);
  });

  test('a page sends nothing on the next file until the room welcomed it there', async () => {
    const room = localRoom();
    const reads = heldReads(room);
    const ana = await member(room, 'Ana', { roomFile: reads.roomFile });
    room.disconnect(ana.handle.session.namespace);
    await settle();
    await key(ana, 0, ' Offline.');
    room.closeFile();
    await settle();

    // Ana heard no save, so the room welcomes her onto its next file at once; while that file
    // reads, she types, and nothing goes before the copy follows
    reads.hold();
    await rejoin(ana);
    await key(ana, 2, ' Reading.');
    const carried = unsentIds(ana);
    expect(carried).toHaveLength(2);
    expect(room.room.order).toBe(0);
    reads.release();
    await settle();
    expect(ana.follows).toEqual([followed(2, carried)]);
    converged(room, ana);
  });

  test('a follow whose connection was replaced while the file read is left to the new one', async () => {
    const room = localRoom();
    const reads = heldReads(room);
    const ana = await member(room, 'Ana', { roomFile: reads.roomFile });
    await key(ana, 0, ' One.');
    room.disconnect(ana.handle.session.namespace);
    await settle();
    await key(ana, 1, ' Offline.');
    const offline = unsentIds(ana);
    room.closeFile();
    reads.hold();
    await comeBack(ana);

    // The page connects again while the first welcome's file reads: that welcome counts no more
    ana.handle.session.reconnect();
    await settle();
    reads.release();
    await settle();
    expect(ana.follows).toEqual([followed(2, offline)]);
    converged(room, ana);
  });

  test('a picture the room ordered before its close is read on the next file', async () => {
    const room = localRoom();
    const olive = await member(room, 'Olive', {
      mode: 'edit',
      login: ORGANISER,
      imageDecodePort: decodePort(),
    });
    caretAt(olive, 0, 0);
    const added = await olive.editor.executeImageCommand({
      type: 'insertImage',
      data: GIF,
      mime: 'image/gif',
      widthPoints: 24,
      heightPoints: 24,
    });
    expect(added.ok).toBe(true);
    await settle(16);
    expect(room.room.order).toBe(1);

    room.closeFile();
    expect(room.blob(GIF_HASH)).toEqual(GIF);
    await settle();
    await rejoin(olive);
    const cy = await member(room, 'Cy');
    await settle(16);
    converged(room, olive, cy);
    expect(editorTexts(cy)[0]).toBe('\uFFFCThe fee is 100 USD.');
  });

  test('a picture a restarted room does not hold uploads again before its change goes', async () => {
    const room = localRoom();

    // The first upload answers stored, then the room restarts with a storage that does not hold
    // the picture, as a host that rebuilds what it holds from the room's file and log
    const login = { person: testPerson('Olive'), ...ORGANISER };
    const store = room.uploader(login);
    let uploads = 0;
    const upload: OrderedMediaUploader = async (blob) => {
      uploads += 1;
      if (uploads > 1) {
        return store(blob);
      }

      room.restart(room.room.order);
      await settle();
      return { stored: true };
    };
    const olive = await member(room, 'Olive', {
      mode: 'edit',
      login: ORGANISER,
      upload,
      imageDecodePort: decodePort(),
    });
    caretAt(olive, 0, 0);
    const added = await olive.editor.executeImageCommand({
      type: 'insertImage',
      data: GIF,
      mime: 'image/gif',
      widthPoints: 24,
      heightPoints: 24,
    });
    expect(added.ok).toBe(true);
    await settle(16);
    expect(room.room.order).toBe(0);

    await rejoin(olive);
    await settle(16);
    expect(uploads).toBe(2);
    expect(room.blob(GIF_HASH)).toEqual(GIF);
    expect(room.room.order).toBe(1);
    converged(room, olive);
  });

  test('a decision goes once the changes before it went, not the ones after it', async () => {
    const room = localRoom();
    const login = { person: testPerson('Olive'), ...ORGANISER };
    const store = room.uploader(login);
    let release = (): void => {};
    const upload: OrderedMediaUploader = async (blob) => {
      if (blob.sha256 !== GIF_HASH) {
        return new Promise(() => {});
      }

      await new Promise<void>((resolve) => {
        release = resolve;
      });
      return store(blob);
    };
    const olive = await member(room, 'Olive', {
      mode: 'edit',
      login: ORGANISER,
      upload,
      imageDecodePort: decodePort(),
    });
    const ben = await member(room, 'Ben', { login: PARTY });
    await key(ben, 1, ' Ben.');
    await settle();
    const picture = async (data: Uint8Array): Promise<void> => {
      caretAt(olive, 0, 0);
      const added = await olive.editor.executeImageCommand({
        type: 'insertImage',
        data,
        mime: 'image/gif',
        widthPoints: 24,
        heightPoints: 24,
      });
      expect(added.ok).toBe(true);
      await settle();
    };
    await picture(GIF);
    const decision = olive.handle.session.requestDecision(
      pendingOf(room, 'Ben')[0] ?? '',
      'accepted'
    );
    await picture(GIF_2);
    expect(olive.handle.session.unsentDecisions()).toEqual([decision ?? '']);

    // The first picture is stored; the second, made after the decision, still uploads
    release();
    await settle(16);
    expect(olive.handle.session.unsentDecisions()).toEqual([]);
    expect(pendingOf(room, 'Ben')).toEqual([]);
    expect(unsentIds(olive)).toHaveLength(1);
  });

  test('a decision asks the room only on a connection it welcomed', async () => {
    const room = localRoom();
    const olive = await member(room, 'Olive', { mode: 'edit', login: ORGANISER });
    const ben = await member(room, 'Ben');
    await key(ben, 0, ' Ben.');
    await settle();
    const card = pendingOf(room, 'Ben')[0] ?? '';

    // As soon as the session is ready on the next file, a decision goes
    room.closeFile();
    await settle();
    let decided: string | null = null;
    const stop = olive.handle.session.subscribeStatus((status) => {
      if (status === 'ready') {
        decided = olive.handle.session.requestDecision(card, 'rejected');
      }
    });
    await rejoin(olive);
    await rejoin(ben);
    stop();
    expect(decided).not.toBeNull();
    expect(pendingOf(room, 'Ben')).toEqual([]);
    converged(room, olive, ben);

    // After a reload that ends the session, nothing goes
    await key(ben, 1, ' Again.');
    await settle();
    room.reloadAll('closed');
    await settle();
    expect(
      olive.handle.session.requestDecision(pendingOf(room, 'Ben')[0] ?? '', 'accepted')
    ).toBeNull();
    expect(olive.handle.session.unsentDecisions()).toEqual([]);
  });

  test("a failed read of the room's next file is a dropped link: the page joins again", async () => {
    const room = localRoom();
    let fail = false;
    const ana = await member(room, 'Ana', {
      roomFile: async (location) => {
        if (fail) {
          fail = false;
          throw new Error('not found');
        }

        return roomFileOf(room, location);
      },
    });
    room.disconnect(ana.handle.session.namespace);
    await settle();
    await key(ana, 0, ' Offline.');
    const offline = unsentIds(ana);
    room.closeFile();
    fail = true;
    await rejoin(ana);
    expect(ana.handle.session.status()).toBe('disconnected');
    expect(ana.follows).toEqual([]);
    await rejoin(ana);
    expect(ana.follows).toEqual([followed(2, offline)]);
    converged(room, ana);
  });
});
