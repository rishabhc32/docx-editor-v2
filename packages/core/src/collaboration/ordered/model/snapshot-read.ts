// Reads a room's saved item list (checkpoint version 6, design D14) from an untrusted file: strict
// JSON with a size limit and no prototype keys, every field through the field table's codec, the
// Word XML by value through the engine's bounded reader, then the document's own rules.

import type { OoxmlPackage } from '../../../store/package/ooxml-package.ts';
import { isValidXmlText } from '../../../store/package/sinks.ts';
import { XML_HARD_MAX_BYTES } from '../../../store/package/xml-reader.ts';
import { attempt, fieldsOf, Invalid, required } from '../change/read.ts';
import { sha256 } from '../change/resources.ts';
import { orderedBlobHash } from '../protocol/blobs.ts';
import {
  createOrderedDocument,
  indexOrderedStory,
  isSplitEdge,
  orderedStoryTree,
  suggestionsOf,
} from './document.ts';
import { personsFit } from './person.ts';
import type { OrderedFileMedia } from './resources.ts';
import { readInt, readXmlString, type SnapshotReadContext } from './snapshot-codec.ts';
import { SnapshotNodeReader } from './snapshot-nodes.ts';
import { restoreSide } from './snapshot-side.ts';
import {
  DOCUMENT_CODEC,
  headerText,
  MEDIA_CODEC,
  SNAPSHOT_FORMAT,
  SNAPSHOT_VERSION,
  type SnapshotHeader,
} from './snapshot-write.ts';
import { isUnit, type OrderedDocument, type OrderedItem, type OrderedStory } from './types.ts';

/** Why a saved item list does not read: as a checkpoint's refusals name it. */
type SnapshotRefusal = 'checkpoint-format' | 'checkpoint-version' | 'checkpoint-content';

/** The fields before the body, as a checkpoint's header names them. */
type SnapshotHeaderRead =
  | { readonly ok: true; readonly header: SnapshotHeader }
  | { readonly ok: false; readonly reason: SnapshotRefusal };

/** The body of a room file read: its document and media, or why it does not read. */
type SnapshotRead =
  | {
      readonly ok: true;
      readonly document: OrderedDocument;
      /** The file media of the base, by reference, not yet checked against it. */
      readonly media: readonly OrderedFileMedia[];
    }
  | { readonly ok: false; readonly reason: SnapshotRefusal };

const BODY_FIELDS = new Set(['media', 'document', 'side']);

/** The most bytes the header's text takes: a format name of 256 characters, all escaped. */
const HEADER_MAX_BYTES = 4096;

/** The text after the header's fields, where the body starts. */
const BODY_START = ',"body":';

/**
 * The header of a room file: its text before the body, read alone, so a caller learns the base it
 * names before it reads the body. The body read then checks that the file starts with exactly
 * this header's text.
 */
export function readSnapshotHeader(bytes: Uint8Array): SnapshotHeaderRead {
  if (bytes.byteLength > XML_HARD_MAX_BYTES) {
    return { ok: false, reason: 'checkpoint-content' };
  }

  // A cut character at the end decodes to a replacement character after the body's start
  const text = new TextDecoder().decode(bytes.subarray(0, HEADER_MAX_BYTES));
  const end = text.indexOf(BODY_START);
  if (end < 0) {
    return { ok: false, reason: 'checkpoint-content' };
  }

  const read = attempt(() => headerOf(jsonOf(() => `${text.slice(0, end)}}`)));
  if (!read.ok) {
    return { ok: false, reason: 'checkpoint-content' };
  }

  const header = read.value;
  if (header.format !== SNAPSHOT_FORMAT) {
    return { ok: false, reason: 'checkpoint-format' };
  }

  if (header.reads > SNAPSHOT_VERSION || header.version < SNAPSHOT_VERSION) {
    return { ok: false, reason: 'checkpoint-version' };
  }

  return { ok: true, header };
}

/**
 * The document the body of a room file holds, under the Word file number its loaded spaces hold.
 * `header` is the file's (`readSnapshotHeader`); `base` is the package of the room's base it
 * names, whose parts the saved nodes name.
 */
export function readSnapshotJson(
  bytes: Uint8Array,
  header: SnapshotHeader,
  base: OoxmlPackage
): SnapshotRead {
  const body = bodyOf(bytes, header);
  if (body === null) {
    return { ok: false, reason: 'checkpoint-content' };
  }

  const read = attempt(() => {
    const value = jsonOf(() => new TextDecoder('utf-8', { fatal: true }).decode(body));
    return documentOf(fieldsOf(value, 'body', BODY_FIELDS), base, header.file);
  });
  return read.ok ? { ok: true, ...read.value } : { ok: false, reason: 'checkpoint-content' };
}

/**
 * The value of the JSON text `text` gives. No reviver: every object goes through a strict reader,
 * which refuses a key that reaches a prototype.
 *
 * @throws Invalid when the text does not decode or parse.
 */
function jsonOf(text: () => string): unknown {
  try {
    return JSON.parse(text());
  } catch {
    throw new Invalid('invalid-value', '', 'not JSON');
  }
}

/** The header's fields. */
function headerOf(value: unknown): SnapshotHeader {
  const f = fieldsOf(
    value,
    '',
    new Set(['format', 'version', 'reads', 'file', 'order', 'base', 'sha256'])
  );
  const b = fieldsOf(required(f, 'base'), 'base', new Set(['sha256', 'size']));
  const count = (fields: typeof f, key: string) => readInt(required(fields, key), key, 0);
  return {
    format: readXmlString(required(f, 'format'), 'format', 1, 256),
    version: count(f, 'version'),
    reads: count(f, 'reads'),
    file: count(f, 'file'),
    order: count(f, 'order'),
    base: { sha256: sha256(required(b, 'sha256'), 'base.sha256'), size: count(b, 'size') },
    sha256: sha256(required(f, 'sha256'), 'sha256'),
  };
}

/**
 * The body's bytes, or null: the file must be the header's text, the body, and `}`, and the
 * body's bytes must give the header's checksum, so the body read is the body the writer hashed.
 */
function bodyOf(bytes: Uint8Array, header: SnapshotHeader): Uint8Array | null {
  const head = new TextEncoder().encode(headerText(header));
  if (bytes.byteLength <= head.byteLength || bytes[bytes.byteLength - 1] !== 0x7d) {
    return null;
  }

  for (let k = 0; k < head.byteLength; k += 1) {
    if (bytes[k] !== head[k]) {
      return null;
    }
  }

  const body = bytes.subarray(head.byteLength, bytes.byteLength - 1);
  return orderedBlobHash(body) === header.sha256 ? body : null;
}

/**
 * The document and media of a checked body.
 *
 * @throws Invalid when a field does not read or the document breaks one of its rules.
 */
function documentOf(
  body: ReturnType<typeof fieldsOf>,
  base: OoxmlPackage,
  file: number
): { readonly document: OrderedDocument; readonly media: readonly OrderedFileMedia[] } {
  const nodes = new SnapshotNodeReader(base);
  const doc = createOrderedDocument(file);
  const stories: (readonly OrderedItem[])[] = [];
  const r: SnapshotReadContext = {
    nodes,
    item: (value, path) => {
      const [s, k] = Array.isArray(value) && value.length === 2 ? value : [];
      const found = typeof s === 'number' && typeof k === 'number' ? stories[s]?.[k] : undefined;
      if (found === undefined) {
        throw new Invalid('invalid-value', path, 'no item');
      }

      return found;
    },
    suggestions: (suggestions) => {
      for (const [id, suggestion] of suggestions) {
        doc.suggestions.set(id, suggestion);
      }

      return doc.suggestions;
    },
    tree: (items) => {
      stories.push(items);
      return orderedStoryTree(doc, items);
    },
    story: (story) => {
      if (doc.stories.has(story.name)) {
        throw new Invalid('repeated-id', 'stories', story.name);
      }

      return indexOrderedStory(doc, story);
    },
  };
  const media = MEDIA_CODEC.read(required(body, 'media'), 'media', r);
  const read = DOCUMENT_CODEC.read(required(body, 'document'), 'document', r);
  Object.assign(doc, read, { stories: doc.stories, suggestions: doc.suggestions });
  restoreSide(doc, required(body, 'side'), r);
  nodes.check();
  const fault = documentFault(doc, read.stories);
  if (fault !== null) {
    throw new Invalid('invalid-value', 'document', fault);
  }

  return { document: doc, media };
}

/**
 * What breaks the document's rules (design D14), or null: a person under another name, a story
 * under another name, a space in two stories, two items over one unit, a container edge with no
 * partner, a unit after a story's last paragraph mark, a label of no suggestion, a tree whose sums
 * do not add up.
 */
function documentFault(
  doc: OrderedDocument,
  stories: ReadonlyMap<string, OrderedStory>
): string | null {
  if (!personsFit(doc)) {
    return "a person under another person's name";
  }

  const spaces = new Set<string>();
  for (const [name, story] of stories) {
    if (story.name !== name) {
      return `story ${name}`;
    }

    // A split edge sums by its partner's items, which are indexed only after its tree is built
    for (const item of story.tree.items()) {
      if (isSplitEdge(item)) {
        story.tree.update(item);
      }
    }

    const fault = storyFault(doc, story, spaces);
    if (fault !== null) {
      return `${name}: ${fault}`;
    }
  }

  return null;
}

/**
 * Whether a unit's model text fits it as the model holds it: a text has one character per unit,
 * each one XML can hold (compose writes it); an atom has one unit and one character.
 */
function unitTextFits(item: OrderedItem): boolean {
  if (item.kind === 'text') {
    return item.text.length === item.length && isValidXmlText(item.text);
  }

  return item.kind !== 'atom' || (item.length === 1 && item.text.length === 1);
}

function storyFault(doc: OrderedDocument, story: OrderedStory, spaces: Set<string>): string | null {
  for (const [space, items] of story.spaces) {
    if (spaces.has(space)) {
      return `space ${space} in two stories`;
    }

    spaces.add(space);
    for (let k = 1; k < items.length; k += 1) {
      if (items[k - 1]!.offset + items[k - 1]!.length > items[k]!.offset) {
        return `two items over one unit of ${space}`;
      }
    }
  }

  const open = new Map<string, number>();
  let afterMark = false;
  for (const item of story.tree.items()) {
    for (const id of suggestionsOf(item)) {
      if (!doc.suggestions.has(id)) {
        return `a label of no suggestion: ${id}`;
      }
    }

    if (!unitTextFits(item)) {
      return `a unit's text that does not fit it: ${item.space} ${item.offset}`;
    }

    if (item.kind === 'open' || item.kind === 'close') {
      const key = `${item.token ?? ''} ${item.pair ?? ''}`;
      const depth = (open.get(key) ?? 0) + (item.kind === 'open' ? 1 : -1);
      if (depth < 0) {
        return `a close item with no open item: ${key}`;
      }

      open.set(key, depth);
    }

    afterMark = item.kind === 'mark' ? false : afterMark || isUnit(item);
  }

  for (const [key, depth] of open) {
    if (depth !== 0) {
      return `an open item with no close item: ${key}`;
    }
  }

  if (afterMark) {
    return 'a unit after the last paragraph mark';
  }

  const problems = story.tree.checkInvariants(
    (a, b) => a.units === b.units && a.shown === b.shown && a.marks === b.marks
  );
  return problems[0] ?? null;
}
