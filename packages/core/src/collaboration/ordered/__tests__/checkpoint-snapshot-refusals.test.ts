// A checkpoint of version 6 is untrusted (design D14): a file that is not what the writer wrote is
// refused with its code, whatever field is wrong.

import { describe, expect, test } from 'bun:test';
import { strFromU8, strToU8 } from 'fflate';
import type { OoxmlElement } from '../../../store/package/ooxml-tree.ts';
import {
  openOrderedCheckpoint,
  openOrderedWordFile,
  orderedCheckpointBase,
  OrderedWordFileError,
} from '../client/open.ts';
import { createOrderedItem } from '../model/document.ts';
import { FILE_MEDIA, ITEM } from '../model/snapshot-fields.ts';
import type { OrderedDocument, OrderedItem } from '../model/types.ts';
import { readSnapshotHeader } from '../model/snapshot-read.ts';
import { headerText, type SnapshotHeader } from '../model/snapshot-write.ts';
import { orderedBlobHash } from '../protocol/blobs.ts';
import { ROOM_FACTS } from './checkpoint-fixture.ts';
import { checkpointBytes } from './fold-check.ts';
import { documentView, itemJson, itemViews, recordView, type RecordView } from './snapshot-json.ts';
import { wordBaseOfFile } from './word-bases.ts';

/** The room facts' checkpoint. */
async function checkpoint(): Promise<Uint8Array> {
  const { document: doc, base } = openOrderedWordFile(ROOM_FACTS.source, { file: 1 });
  ROOM_FACTS.edit(doc);
  return checkpointBytes(doc, base);
}

const FILE = checkpoint();

/** The room's base the room facts' checkpoint names. */
const WORD_BASE = wordBaseOfFile(ROOM_FACTS.source);

type Json = Record<string, unknown>;

/**
 * The checkpoint with its JSON changed by `change` and its body's text by `edit`, the checksum
 * made again unless `raw`.
 */
async function changed(
  change: (header: Json, body: Json) => void,
  raw = false,
  edit = (text: string) => text
) {
  const value = JSON.parse(strFromU8(await FILE)) as Json;
  const body = value.body as Json;
  const header = { ...value };
  delete header.body;
  change(header, body);
  const bodyText = edit(JSON.stringify(body));
  const sha256 = raw ? header.sha256 : orderedBlobHash(strToU8(bodyText));
  const head = headerText({ ...(header as unknown as SnapshotHeader), sha256: String(sha256) });
  return strToU8(`${head}${bodyText}}`);
}

/** Why `run` does not open a file, or 'opens'. */
function refusalOf(run: () => unknown): string {
  try {
    run();
    return 'opens';
  } catch (error) {
    if (error instanceof OrderedWordFileError) {
      return error.reason;
    }

    throw error;
  }
}

/** Why the checkpoint does not open with `wordBase`, or 'opens'. */
const refusal = (bytes: Uint8Array, wordBase = WORD_BASE): string =>
  refusalOf(() => openOrderedCheckpoint(bytes, { file: 2, wordBase }));

/** The checkpoint of the room facts, written from their document changed by `change`. */
async function written(change: (doc: OrderedDocument) => void): Promise<Uint8Array> {
  const { document: doc, base } = openOrderedWordFile(ROOM_FACTS.source, { file: 1 });
  ROOM_FACTS.edit(doc);
  change(doc);
  return checkpointBytes(doc, base);
}

/** The first item of the main story. */
const firstItem = (body: Json): RecordView => itemViews(body)[0]!;

/** The first plain object inside a value of the body. */
function firstObjectIn(value: unknown): object {
  const found = (json: unknown): object | undefined => {
    if (Array.isArray(json)) {
      return json.map(found).find(Boolean);
    }

    return typeof json === 'object' && json !== null ? json : undefined;
  };
  return found(value)!;
}

/** Two items of one space, in order, in the main story. */
function itemsOfOneSpace(doc: OrderedDocument): readonly [OrderedItem, OrderedItem] {
  const [story] = doc.stories.values();
  const items = [...story!.spaces.values()].find((list) => list.length > 1)!;
  return [items[0]!, items[1]!];
}

/** The first item of `kind`, with its model text changed by `change`. */
function withText(doc: OrderedDocument, kind: 'text' | 'atom', change: (text: string) => string) {
  const items = [...doc.stories.values()].flatMap((story) => story.tree.toArray());
  const item: { text: string } = items.find((each) => each.kind === kind)!;
  item.text = change(item.text);
}

/** A case: its name, how it changes the file, its refusal, and whether its checksum stays. */
type Case = readonly [string, (header: Json, body: Json) => void, string, boolean?];

/** Last counters that do not read. */
const LAST_COUNTERS: readonly (readonly [string, [string, number][]])[] = [
  [
    'out of namespace order',
    [
      ['b', 1],
      ['a', 2],
    ],
  ],
  [
    'a repeated namespace',
    [
      ['a', 1],
      ['a', 2],
    ],
  ],
  ['a namespace past its pattern', [['a:b', 1]]],
  ['a counter of 0', [['a', 0]]],
  ['a counter past 15 digits', [['a', 10 ** 15]]],
];

describe('a checkpoint of version 6 that is not as written', () => {
  test('opens when only its checksum was made again', async () => {
    expect(refusal(await changed(() => undefined))).toBe('opens');
  });

  // Each change is the first value the reader meets that is not as written
  const cases: readonly Case[] = [
    [
      'a body that does not match its checksum',
      (_, body) => documentView(body).set('counters', [0]),
      'checkpoint-content',
      true,
    ],
    ['another format', (header) => (header.format = 'other'), 'checkpoint-format'],
    ['a version a later reader needs', (header) => (header.reads = 7), 'checkpoint-version'],
    ['a negative order number', (header) => (header.order = -1), 'checkpoint-content'],
    ['an order number in parts', (header) => (header.order = 1.5), 'checkpoint-content'],
    ['a missing field', (_, body) => documentView(body).delete('counters'), 'checkpoint-content'],
    [
      'an unknown field',
      (_, body) => {
        const document = body.document as number[];
        document[0] = document[0]! + 2 ** 30;
      },
      'checkpoint-content',
    ],
    [
      'a value of no field',
      (_, body) => (body.document as unknown[]).push(0),
      'checkpoint-content',
    ],
    ['a wrong type', (_, body) => firstItem(body).set('offset', '0'), 'checkpoint-content'],
    ['a negative number', (_, body) => firstItem(body).set('offset', -1), 'checkpoint-content'],
    ['an unsafe number', (_, body) => firstItem(body).set('length', 2 ** 60), 'checkpoint-content'],
    ['an unknown kind', (_, body) => firstItem(body).set('kind', 99), 'checkpoint-content'],
    ['a kind by its name', (_, body) => firstItem(body).set('kind', 'text'), 'checkpoint-content'],
    [
      'a base node out of range',
      (_, body) => firstItem(body).set('node', 99_999),
      'checkpoint-content',
    ],
    [
      'a listed node out of range',
      (_, body) => firstItem(body).set('node', [99_999]),
      'checkpoint-content',
    ],
    [
      'a repeated suggestion',
      (_, body) => {
        const suggestions = documentView(body).get('suggestions') as unknown[];
        suggestions.push(suggestions[0]);
      },
      'checkpoint-content',
    ],
    ...LAST_COUNTERS.map(
      ([name, counters]): Case => [
        `last counters ${name}`,
        (_, body) => documentView(body).set('lastCounters', counters),
        'checkpoint-content',
      ]
    ),
  ];
  for (const [name, change, reason, raw] of cases) {
    test(`refuses ${name}: ${reason}`, async () => {
      expect(refusal(await changed(change, raw))).toBe(reason);
    });
  }

  /** A document that breaks one of its rules: the writer writes it, the reader refuses it. */
  const rules: readonly (readonly [string, (doc: OrderedDocument) => void])[] = [
    [
      'a label of no suggestion',
      (doc) => {
        const [story] = doc.stories.values();
        story!.tree.toArray()[0]!.by = 'S:none';
      },
    ],
    // The tree sums a unit by its length, and compose writes its text
    ['a text of another length than its units', (doc) => withText(doc, 'text', (t) => `${t}Zq`)],
    [
      'a text that XML cannot hold',
      (doc) => withText(doc, 'text', (t) => `${t.slice(0, -1)}\u0001`),
    ],
    ['an atom of two characters', (doc) => withText(doc, 'atom', () => 'Zq')],
    [
      'two items over one unit',
      (doc) => {
        const [first, second] = itemsOfOneSpace(doc);
        (second as { offset: number }).offset = first.offset;
      },
    ],
    // A card never shows one name for another person
    [
      "a suggestion under another person's name",
      (doc) => {
        const suggestion = doc.suggestions.get('S:quin:1.1')!;
        suggestion.attribution = { ...suggestion.attribution, author: 'Pia' };
      },
    ],
    [
      "a comment under another person's name",
      (doc) => {
        const comment = doc.comments.get('1001645124')!;
        doc.comments.set('1001645124', { ...comment, author: 'Quin' });
      },
    ],
    [
      "an attribution before a change under another person's name",
      (doc) => {
        const { attribution } = doc.suggestions.get('S:quin:1.1')!;
        doc.revisionIds.reattributed.set('S:quin:1.1', { ...attribution, author: 'Pia' });
      },
    ],
  ];
  for (const [name, change] of rules) {
    test(`refuses ${name}: checkpoint-content`, async () => {
      expect(refusal(await written(() => undefined))).toBe('opens');
      expect(refusal(await written(change))).toBe('checkpoint-content');
    });
  }

  test("leaves out each item field that holds a new item's value, and reads it given", async () => {
    const { body } = JSON.parse(strFromU8(await FILE)) as { body: Json };
    const { document: doc } = openOrderedCheckpoint(await FILE, { file: 2, wordBase: WORD_BASE });
    const fresh = createOrderedItem({ space: 'b:1:x', kind: 'text' });
    const keys = Object.entries(ITEM).flatMap(([key, field]) => ('stored' in field ? [key] : []));
    const held = (item: OrderedItem) =>
      keys.filter(
        (key) =>
          key === 'space' ||
          key === 'kind' ||
          !Bun.deepEquals(item[key as keyof OrderedItem], fresh[key as keyof OrderedItem])
      ).length;
    const items = [...doc.stories.values()].flatMap((story) => story.tree.toArray());
    expect(itemJson(body).map((item) => item.length - 1)).toEqual(items.map(held));
    expect(refusal(await changed((_, b) => firstItem(b).set('dels', [])))).toBe('opens');
  });

  test('keeps the last counters of each namespace, in namespace order', async () => {
    const counters: [string, number][] = [
      ['a', 10 ** 15 - 1],
      ['b', 1],
    ];
    const bytes = await changed((_, body) => documentView(body).set('lastCounters', counters));
    const { document: doc } = openOrderedCheckpoint(bytes, { file: 2, wordBase: WORD_BASE });
    expect([...doc.lastCounters]).toEqual(counters);
  });

  test('refuses a prototype key anywhere', async () => {
    for (const key of ['__proto__', 'constructor', 'prototype']) {
      // The body, and an object inside it (a property's attributes), whose reader takes any other
      // key
      for (const place of ['body', 'inside'] as const) {
        const bytes = await changed((_, body) => {
          const target = place === 'body' ? body : firstObjectIn(body.document);
          Object.defineProperty(target, key, { value: '', enumerable: true });
        });
        expect({ key, place, reason: refusal(bytes) }).toEqual({
          key,
          place,
          reason: 'checkpoint-content',
        });
      }
    }
  });

  test('refuses a list past the limit of one part before it reads it', () => {
    expect(readSnapshotHeader(new Uint8Array(64 * 1024 * 1024 + 1))).toEqual({
      ok: false,
      reason: 'checkpoint-content',
    });
  });
});

describe("the room's base a checkpoint names", () => {
  const source = ROOM_FACTS.source;

  test('is the Word file the room was first opened from without its media, by SHA-256 and size', async () => {
    const named = { sha256: orderedBlobHash(WORD_BASE), size: WORD_BASE.byteLength };
    expect(orderedCheckpointBase(await FILE)).toEqual(named);
    expect(JSON.parse(strFromU8(await FILE)).base).toEqual(named);
    expect(refusal(await FILE, source)).toBe('checkpoint-base');
  });

  test('opens the checkpoint only with it: checkpoint-base', async () => {
    const bytes = await FILE;
    const other = WORD_BASE.slice();
    other[other.length - 1]! ^= 1;
    expect(refusal(bytes, other)).toBe('checkpoint-base');
    expect(refusal(bytes, new Uint8Array([...WORD_BASE, 0]))).toBe('checkpoint-base');
  });

  const names: readonly (readonly [string, Json])[] = [
    ['another SHA-256', { sha256: '0'.repeat(64) }],
    ['another size', { size: WORD_BASE.byteLength + 1 }],
  ];
  for (const [name, base] of names) {
    test(`refuses a header that names ${name}: checkpoint-base`, async () => {
      const bytes = await changed(
        (header) => (header.base = { ...(header.base as Json), ...base })
      );
      expect(refusal(bytes)).toBe('checkpoint-base');
    });
  }

  test('refuses a header that names no base, or names it in another form', async () => {
    const text = strFromU8(await FILE);
    const base = /"base":(\{[^}]*\}),/.exec(text)![1]!;
    for (const header of [
      text.replace(`"base":${base},`, ''),
      text.replace(base, base.toUpperCase()),
      text.replace(base, base.replace(/"size":\d+/, '"size":-1')),
      text.replace(base, base.replace('}', ',"other":1}')),
    ]) {
      const bytes = strToU8(header);
      expect(refusalOf(() => orderedCheckpointBase(bytes))).toBe('checkpoint-content');
      expect(refusal(bytes)).toBe('checkpoint-content');
    }
  });

  test('is no Word file: not-checkpoint, and a checkpoint is no Word file', async () => {
    const bytes = await FILE;
    expect(refusalOf(() => orderedCheckpointBase(source))).toBe('not-checkpoint');
    expect(refusalOf(() => openOrderedWordFile(bytes, { file: 2 }))).toBe('checkpoint');
  });
});

describe('the media a checkpoint names by reference', () => {
  /** The checkpoint with its media list changed by `change`, given its first medium. */
  const withMedia = (change: (first: RecordView, media: unknown[][]) => void) =>
    changed((_, body) => {
      const media = body.media as unknown[][];
      change(recordView(media[0]!, FILE_MEDIA), media);
    });

  /** The first medium again, under another part name. */
  const another = (media: unknown[][], part: string): RecordView => {
    const copy = [...media[0]!];
    media.push(copy);
    const view = recordView(copy, FILE_MEDIA);
    view.set('part', part);
    return view;
  };

  test('opens as written, the base holding none of it', async () => {
    const media = JSON.parse(strFromU8(await FILE)).body.media as unknown[][];
    expect(media).toHaveLength(1);
    expect(refusal(await withMedia(() => undefined))).toBe('opens');
    expect(
      refusal(
        await withMedia((_, list) => void another(list, '/word/media/blue.png').set('entry', 0))
      )
    ).toBe('opens');
  });

  const cases: readonly (readonly [string, (first: RecordView, media: unknown[][]) => void])[] = [
    ['a part the base holds', (first) => first.set('part', '/word/document.xml')],
    ['a part the base holds, in another case', (first) => first.set('part', '/WORD/Document.xml')],
    [
      'a part name not in normal form',
      (first) => first.set('part', '/word/media/../media/red.png'),
    ],
    [
      'a part named twice',
      (_, media) => void another(media, '/WORD/MEDIA/RED.PNG').set('entry', 0),
    ],
    ['a place another medium takes', (_, media) => void another(media, '/word/media/blue.png')],
    ['a place past the entries', (first) => first.set('entry', 99_999)],
    [
      'a type the content types do not give it',
      (first) => first.set('contentType', (first.get('contentType') as number) + 1),
    ],
  ];
  for (const [name, change] of cases) {
    test(`refuses ${name}: checkpoint-content`, async () => {
      expect(refusal(await withMedia(change))).toBe('checkpoint-content');
    });
  }
});

describe('the writer', () => {
  /** What the writer throws for the room facts' document changed by `change`, or 'writes'. */
  async function writeError(change: (doc: OrderedDocument) => void): Promise<unknown> {
    try {
      await written(change);
      return 'writes';
    } catch (error) {
      return error;
    }
  }

  test('refuses a resource of no kind it knows: RangeError', async () => {
    const error = await writeError((doc) => {
      doc.resources.added.set('p:x', { kind: 'other' } as never);
    });
    expect(error).toBeInstanceOf(RangeError);
  });

  test('refuses an attribute of no kind it knows: RangeError', async () => {
    const error = await writeError((doc) => {
      const items = [...doc.stories.values()].flatMap((story) => story.tree.toArray());
      const item: { face: unknown } = items.find((each) => each.face !== null)!;
      const face = item.face as OoxmlElement;
      const attribute = { kind: 'other', namespaceUri: '', localName: 'other', value: '' };
      item.face = { ...face, attributes: [...face.attributes, attribute] };
    });
    expect(error).toBeInstanceOf(RangeError);
  });
});
