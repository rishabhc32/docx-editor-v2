// A prompt that a suggestion replaces is kept where Word keeps every prompt: the glossary.

import { buildingBlocksOf, glossaryPartOf } from '../package/building-blocks.ts';
import { orderedContentControlProperties } from '../package/content-control-nodes.ts';
import { relativeTarget } from '../package/custom-xml-part.ts';
import {
  createNodeIdAllocator,
  insertChildren,
  replaceNode,
  type EditOptions,
  type RetainedPrompt,
} from '../package/ooxml-edit.ts';
import { withPart, type OoxmlPackage } from '../package/ooxml-package.ts';
import { resolveInternalTarget } from '../package/opc-names.ts';
import {
  relationshipsOf,
  relsPartNameFor,
  withNewPart,
  withRelationship,
  withRelationshipRecord,
  withRelationshipsPartFor,
} from '../package/package-edit.ts';
import type { RelationshipRecord } from '../package/relationships.ts';
import { normalizedFingerprintAttributes } from '../package/ooxml-serialize.ts';
import { fnv1a32 } from '../package/para-id.ts';
import { W14_NAMESPACE_URI, WML_NAMESPACE_URI } from '../package/ooxml-shared.ts';
import {
  readOoxmlPart,
  type OoxmlElement,
  type OoxmlNamespaceBinding,
  type OoxmlNode,
  type OoxmlPart,
} from '../package/ooxml-tree.ts';
import { commentsPartNameForStory } from '../package/comment-lifecycle-scan.ts';
import { relationshipIdsIn } from './clipboard-fragment-closure.ts';
import { commentsOfPart } from './comment-reads.ts';
import { isInlineControl, isWml, isZeroLengthMark } from './content-control-checkbox.ts';
import { isCommentAnchorRun, withoutNodes } from './content-control-value-content.ts';
import {
  preservedRevisionProperty,
  rejectedPropertyChildren,
} from './revision-property-records.ts';
import { wmlElement } from './tree-op-content-controls.ts';
import { recordedProperties } from './tree-op-tracked-properties.ts';
import {
  attributeValueOf,
  cloneWithNewIds,
  contentControlContentOf,
  contentControlPropertiesOf,
  isShowingPlaceholder,
} from './tree-op-nodes.ts';

const GLOSSARY_PART_NAME = '/word/glossary/document.xml';
const GLOSSARY_CONTENT_TYPE =
  'application/vnd.openxmlformats-officedocument.wordprocessingml.document.glossary+xml';
const GLOSSARY_RELATIONSHIP_TYPE =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/glossaryDocument';

/** Bounds on the walk that names a prompt: its content comes from the file. */
const MAX_DEPTH = 64;
const MAX_NODES = 20_000;

/** The `w:docPart/@w:val` a control names, whether or not the glossary holds that block. */
function referencedDocPart(control: OoxmlNode): string | undefined {
  const sdtPr = contentControlPropertiesOf(control);
  const placeholder = sdtPr?.children.find((child) => isWml(child, 'placeholder'));
  if (!placeholder || placeholder.kind === 'textValue') return undefined;
  const docPart = placeholder.children.find((child) => isWml(child, 'docPart'));
  if (!docPart || docPart.kind === 'textValue') return undefined;
  const name = docPart.attributes.find((attribute) => attribute.localName === 'val')?.value.trim();
  return name && name.length <= 512 ? name : undefined;
}

/**
 * One entry per node, without ids or paragraph ids, every string quoted: equal prompts give
 * equal text, so they share one block. A text's `xml:space` counts as the oracle counts it
 * (`normalizedFingerprintAttributes`): only where the text needs it, so a prompt read back from
 * a save keeps its name. Null for content past the walk's bounds.
 */
function promptDigestSource(nodes: readonly OoxmlNode[]): string | null {
  const out: string[] = [];
  let visited = 0;
  const visit = (node: OoxmlNode, depth: number): boolean => {
    visited += 1;
    if (visited > MAX_NODES || depth > MAX_DEPTH) return false;
    if (node.kind === 'textValue') {
      out.push(JSON.stringify(node.value));
      return true;
    }

    const attributes = normalizedFingerprintAttributes(node)
      .filter((attribute) => attribute.localName !== 'paraId' && attribute.localName !== 'textId')
      .map((attribute) => [attribute.namespaceUri ?? '', attribute.localName, attribute.value]);
    out.push(`<${JSON.stringify([node.namespaceUri ?? '', node.localName, attributes])}`);
    for (const child of node.children) {
      if (!visit(child, depth + 1)) return false;
    }

    out.push('>');
    return true;
  };
  for (const node of nodes) {
    if (!visit(node, 0)) return null;
  }

  return out.join('');
}

/**
 * A mark that content replacing a prompt keeps in the body beside it (`valueContent`): a
 * zero-length mark or a comment anchor run. Its id names it in the main document.
 */
function isBodyMark(node: OoxmlNode): boolean {
  return isZeroLengthMark(node) || isCommentAnchorRun(node);
}

/**
 * `nodes` with each run's format change record rejected: the run's face before it, as a reject
 * writes it. Content that takes the place of a prompt drops the prompt's runs with any revision
 * on them, as Word does, so the prompt kept for later holds no such record: none stays pending
 * where no card shows it. A paragraph's own records stay (`w:pPr` is not walked), as its mark
 * stays in the body.
 */
export function withRunFormatsRejected(
  nodes: readonly OoxmlNode[],
  depth = 0
): readonly OoxmlNode[] {
  const out = nodes.map((node): OoxmlNode => {
    if (node.kind === 'textValue' || isWml(node, 'pPr') || depth >= MAX_DEPTH) {
      return node;
    }

    const record = isWml(node, 'rPr')
      ? node.children.find((child) => isWml(child, 'rPrChange'))
      : undefined;
    const recorded = record ? recordedProperties(record) : null;
    if (record && recorded) {
      const live = node.children.filter((child) => preservedRevisionProperty('rPrChange', child));
      const children = rejectedPropertyChildren(node, record, recorded, live);
      return { ...node, children } as OoxmlNode;
    }

    const children = withRunFormatsRejected(node.children, depth + 1);
    return children === node.children ? node : ({ ...node, children } as OoxmlNode);
  });
  return out.every((node, k) => node === nodes[k]) ? nodes : out;
}

const COMMENT_MARKERS: ReadonlySet<string> = new Set([
  'commentRangeStart',
  'commentRangeEnd',
  'commentReference',
]);

/** A comment's marker by its name and the comment's id; a comment anchor run by its reference. */
function commentMarkerOf(node: OoxmlNode): { readonly key: string; readonly id: string } | null {
  if (node.kind === 'textValue') {
    return null;
  }

  const marker = isCommentAnchorRun(node)
    ? node.children.find((child) => isWml(child, 'commentReference'))
    : node;
  if (!marker || marker.kind === 'textValue' || marker.namespaceUri !== WML_NAMESPACE_URI) {
    return null;
  }

  const id = attributeValueOf(marker, 'id');
  return COMMENT_MARKERS.has(marker.localName) && id !== undefined
    ? { key: `${marker.localName} ${id}`, id }
    : null;
}

/** The comment markers `part` holds, each by `commentMarkerOf`'s key. */
function commentMarkersIn(part: OoxmlPart): Set<string> {
  const held = new Set<string>();
  const stack: OoxmlNode[] = [part.root];
  for (let node = stack.pop(); node !== undefined; node = stack.pop()) {
    if (node.kind === 'textValue') {
      continue;
    }

    const found = commentMarkerOf(node);
    if (found) {
      held.add(found.key);
    }

    for (const child of node.children) {
      stack.push(child);
    }
  }

  return held;
}

/** The ids of the comments the document holds. */
function commentIdsIn(pkg: OoxmlPackage, part: OoxmlPart): Set<string> {
  const name = commentsPartNameForStory(pkg, part.name);
  const comments = name === null ? undefined : pkg.parts.get(name);
  return new Set(comments ? commentsOfPart(comments).map((comment) => comment.id) : []);
}

/**
 * A prompt's glossary block as `part` shows it: a block keeps a prompt's words with no mark
 * (`promptToRetain`), as Word's own blocks do. A block an earlier build wrote can hold the
 * markers of a comment that ended in the prompt, which the body kept beside the value too, or
 * lost to the block alone. Of a block's marks, only a comment's marker comes into `part`, when
 * `part` lacks it and the document holds the comment, as the room shows it again
 * (`lackedMarker`). Any other mark names an item of the glossary's own document (ECMA-376
 * §17.12), and a bookmark's id and name are unique within the document that holds it
 * (§17.13.6.2).
 */
export function promptBlocksFor(
  pkg: OoxmlPackage,
  part: OoxmlPart,
  blocks: readonly OoxmlNode[]
): readonly OoxmlNode[] {
  let held: ReadonlySet<string> | undefined;
  let comments: ReadonlySet<string> | undefined;
  return withoutNodes(blocks, (node) => {
    if (!isBodyMark(node)) {
      return false;
    }

    const found = commentMarkerOf(node);
    if (!found) {
      return true;
    }

    held ??= commentMarkersIn(part);
    comments ??= commentIdsIn(pkg, part);
    return held.has(found.key) || !comments.has(found.id);
  });
}

/** A 32-digit name in the shape Word gives its own placeholder blocks. */
function blockNameFor(source: string): string {
  return [0, 1, 2, 3]
    .map((seed) =>
      fnv1a32(`${String(seed)}:${source}`)
        .toString(16)
        .toUpperCase()
        .padStart(8, '0')
    )
    .join('');
}

/**
 * The prompt a suggestion is about to remove from `control`, to keep in the glossary, or null
 * when nothing needs keeping: the caller cannot write the glossary, the control does not show a
 * prompt, or the block the control names already holds it.
 *
 * `w:showingPlcHdr` says a control's content IS its prompt (§17.5.2.39), and `w:placeholder`
 * names the glossary block shown once the control is empty again (§17.5.2.25). Suggesting mode
 * removes a prompt without a revision, as Word does, so a reject empties the control. A prompt
 * with no other copy becomes a block in Word's placeholder gallery, and the control names it, so
 * reject, undo, a save and reopen, and Word show the prompt the control had. The block keeps the
 * runs without their format records (`withRunFormatsRejected`), as Word drops them with the runs.
 */
export function promptToRetain(
  part: OoxmlPart,
  control: OoxmlNode,
  options?: EditOptions
): RetainedPrompt | null {
  if (!options?.retainPrompt || !isShowingPlaceholder(control)) return null;
  const named = referencedDocPart(control);
  if (named !== undefined && options.placeholderBlocks?.(named) !== undefined) return null;
  const content = contentControlContentOf(control);
  if (!content) return null;
  const inline = isInlineControl(part, control.id);
  const nodes = withRunFormatsRejected(
    withoutNodes(
      content.children.filter((child) => child.kind !== 'textValue'),
      isBodyMark
    )
  );
  if (nodes.length === 0) return null;
  const source = promptDigestSource(nodes);
  if (source === null) return null;
  return {
    name: named ?? blockNameFor(`${inline ? 'inline' : 'block'}\n${source}`),
    inline,
    nodes,
    owner: part.name,
  };
}

/**
 * `control` naming `name` as its placeholder block, in schema order. A control that already
 * names a block keeps that reference: the block is written under the name it gives.
 */
export function withPlaceholderReference(
  control: OoxmlElement,
  name: string,
  nextId: () => string
): OoxmlElement {
  if (referencedDocPart(control) !== undefined) return control;
  const sdtPr = contentControlPropertiesOf(control);
  if (!sdtPr) return control;
  const reference = wmlElement(nextId, 'placeholder', {
    children: [wmlElement(nextId, 'docPart', { attributes: [['val', name]] })],
  });
  const children = orderedContentControlProperties([...sdtPr.children, reference]);
  const properties = { ...sdtPr, children } as OoxmlNode;
  return {
    ...control,
    children: control.children.map((child) => (child.id === sdtPr.id ? properties : child)),
  } as OoxmlElement;
}

/** The glossary entry named `name` as `part` shows it (`promptBlocksFor`), if the package has one. */
export function promptBlocksIn(
  pkg: OoxmlPackage,
  part: OoxmlPart,
  name: string
): readonly OoxmlNode[] | undefined {
  const blocks = placeholderBlocksIn(pkg, name);
  return blocks && promptBlocksFor(pkg, part, blocks);
}

/** The blocks of the glossary entry named `name`, or undefined when the package has none. */
export function placeholderBlocksIn(
  pkg: OoxmlPackage,
  name: string
): readonly OoxmlNode[] | undefined {
  return buildingBlocksOf(pkg).find((block) => block.name === name)?.blocks;
}

/**
 * `pkg` with a new glossary document holding `prompts`, related from the main part, or `pkg`
 * itself when one cannot be added. The part is built whole before it joins the package, and
 * nothing is written unless the main part can take the relationship.
 */
function withNewGlossary(pkg: OoxmlPackage, prompts: readonly RetainedPrompt[]): OoxmlPackage {
  const main = pkg.mainDocumentPart;
  const rels = withRelationshipsPartFor(pkg, main);
  if (!rels.parts.has(relsPartNameFor(main))) return pkg;
  const parsed = readOoxmlPart(
    `<w:glossaryDocument xmlns:w="${WML_NAMESPACE_URI}"><w:docParts/></w:glossaryDocument>`,
    { name: GLOSSARY_PART_NAME, contentType: GLOSSARY_CONTENT_TYPE }
  );
  if (!parsed.ok) return pkg;
  const root = parsed.part.root;
  const docParts = root.children.find((child) => isWml(child, 'docParts'));
  if (!docParts || docParts.kind === 'textValue') return pkg;
  const nextId = createNodeIdAllocator(parsed.part);
  const blocks = prompts.map((p) => placeholderBlock(p, nextId));
  const bindings = bindingsFor(root, blocks);
  if (bindings === null) {
    return pkg;
  }

  const namespaceBindings = [...root.namespaceBindings, ...bindings];
  const filled = { ...docParts, children: blocks };
  const whole = { ...root, namespaceBindings, children: [filled] } as OoxmlElement;
  const created = withNewPart(rels, GLOSSARY_PART_NAME, whole, GLOSSARY_CONTENT_TYPE);
  if (!created.parts.has(GLOSSARY_PART_NAME)) return pkg;
  const related = withRelationship(
    created,
    main,
    GLOSSARY_RELATIONSHIP_TYPE,
    relativeTarget(main, GLOSSARY_PART_NAME)
  );
  return related.ok ? related.pkg : pkg;
}

/**
 * A copy of `node` for the glossary, with fresh node ids and without `w14:paraId` and
 * `w14:textId`: those name paragraphs of the story, and a restore mints its own.
 */
function glossaryCopy(node: OoxmlNode, nextId: () => string, depth = 0): OoxmlNode {
  if (node.kind === 'textValue' || depth > MAX_DEPTH) return cloneWithNewIds(node, nextId);
  const attributes = node.attributes.filter(
    (attribute) =>
      attribute.namespaceUri !== W14_NAMESPACE_URI ||
      (attribute.localName !== 'paraId' && attribute.localName !== 'textId')
  );
  return {
    ...node,
    id: nextId(),
    attributes,
    children: node.children.map((child) => glossaryCopy(child, nextId, depth + 1)),
  } as OoxmlNode;
}

/** Word's own form of a placeholder block: the placeholder gallery, inserted as content. */
function placeholderBlock(prompt: RetainedPrompt, nextId: () => string): OoxmlElement {
  const name = prompt.name;
  const hex = /^[0-9A-F]{32}$/.test(name) ? name : blockNameFor(name);
  const guid = `{${hex.slice(0, 8)}-${hex.slice(8, 12)}-${hex.slice(12, 16)}-${hex.slice(16, 20)}-${hex.slice(20)}}`;
  const copies = prompt.nodes.map((node) => glossaryCopy(node, nextId));
  const body = prompt.inline
    ? [wmlElement(nextId, 'p', { kind: 'paragraph' as OoxmlNode['kind'], children: copies })]
    : copies;
  const value = (localName: string, val: string) =>
    wmlElement(nextId, localName, { attributes: [['val', val]] });
  return wmlElement(nextId, 'docPart', {
    children: [
      wmlElement(nextId, 'docPartPr', {
        children: [
          value('name', name),
          wmlElement(nextId, 'category', {
            children: [value('name', 'General'), value('gallery', 'placeholder')],
          }),
          wmlElement(nextId, 'types', { children: [value('type', 'bbPlcHdr')] }),
          wmlElement(nextId, 'behaviors', { children: [value('behavior', 'content')] }),
          value('guid', guid),
        ],
      }),
      wmlElement(nextId, 'docPartBody', { children: body }),
    ],
  });
}

/** `pkg` with `prompts` appended to the glossary it already has, or `pkg` itself. */
function withBlocksAdded(pkg: OoxmlPackage, prompts: readonly RetainedPrompt[]): OoxmlPackage {
  const glossary = glossaryPartOf(pkg);
  const docParts = glossary?.root.children.find((child) => isWml(child, 'docParts'));
  if (!glossary || !docParts || docParts.kind === 'textValue') return pkg;
  const nextId = createNodeIdAllocator(glossary);
  const blocks = prompts.map((prompt) => placeholderBlock(prompt, nextId));
  const bindings = bindingsFor(glossary.root, blocks);
  if (bindings === null) {
    return pkg;
  }

  // The root binds the blocks' prefixes in the same edit, through the edit primitives
  const options = { deferValidation: true };
  const root = {
    ...glossary.root,
    namespaceBindings: [...glossary.root.namespaceBindings, ...bindings],
  };
  const bound =
    bindings.length === 0
      ? { ok: true as const, part: glossary }
      : replaceNode(glossary, root.id, root, options);
  if (!bound.ok) {
    return pkg;
  }

  const written = insertChildren(
    bound.part,
    docParts.id,
    docParts.children.length,
    blocks,
    options
  );
  return written.ok ? withPart(pkg, written.part) : pkg;
}

/**
 * The bindings that the prefixes of `blocks` need and `root` lacks, or null when `root` binds
 * one of them to another namespace. A block keeps the prefixes of the part that showed it (`r`
 * on a link), and a prefix must be bound where it is used; a prefix a block binds itself is
 * its own.
 */
function bindingsFor(
  root: OoxmlElement,
  blocks: readonly OoxmlNode[]
): OoxmlNamespaceBinding[] | null {
  const bound = new Map(root.namespaceBindings.map((binding) => [binding.prefix, binding]));
  const added: OoxmlNamespaceBinding[] = [];
  let clash = false;
  const need = (prefix: string | undefined, namespaceUri: string, own: ReadonlySet<string>) => {
    if (prefix === undefined || prefix === 'xml' || own.has(prefix)) {
      return;
    }

    const binding = bound.get(prefix);
    if (binding === undefined) {
      const minted = { prefix, namespaceUri };
      bound.set(prefix, minted);
      added.push(minted);
    } else if (binding.namespaceUri !== namespaceUri) {
      clash = true;
    }
  };
  const visit = (node: OoxmlNode, own: ReadonlySet<string>, depth: number): void => {
    if (node.kind === 'textValue' || depth > MAX_DEPTH) {
      return;
    }

    const inScope =
      node.namespaceBindings.length === 0
        ? own
        : new Set([...own, ...node.namespaceBindings.map((binding) => binding.prefix)]);
    need(node.prefix, node.namespaceUri, inScope);
    for (const attribute of node.attributes) {
      need(attribute.prefix, attribute.namespaceUri, inScope);
    }

    for (const child of node.children) {
      visit(child, inScope, depth + 1);
    }
  };
  for (const block of blocks) {
    visit(block, new Set(), 0);
  }

  return clash ? null : added;
}

/** A relationship a caller writes after the prompts are kept (the room's own), by owner and id. */
export type LaterRelationships = (
  owner: string,
  id: string
) => Omit<RelationshipRecord, 'order'> | undefined;

/**
 * `pkg` with each prompt as a glossary block, creating the glossary when the package has none,
 * and each part that changed named in `touched`. A block of the same name is not written twice,
 * nor one whose relationship ids the glossary cannot keep (`keepsRelationships`); `later` names
 * the relationships the caller writes after this. Returns `pkg` itself when the glossary cannot be
 * written, so a decision falls back to the type's own prompt rather than refusing the edit.
 *
 * The op that replaces a prompt only reports the block (`EditOptions.retainPrompt`); the store
 * transaction that ran the op writes it here, in the same package edit, so one undo step and one
 * collaboration journal hold both.
 */
export function withRetainedPrompts(
  pkg: OoxmlPackage,
  prompts: readonly RetainedPrompt[],
  touched: Set<string>,
  later?: LaterRelationships
): OoxmlPackage {
  const glossary = glossaryPartOf(pkg)?.name;
  const claimed = new Map<string, string>();
  const pending = prompts.filter(
    (prompt, index) =>
      prompts.findIndex((other) => other.name === prompt.name) === index &&
      placeholderBlocksIn(pkg, prompt.name) === undefined &&
      keepsRelationships(pkg, glossary, prompt, claimed, later)
  );
  if (pending.length === 0) return pkg;
  const written = glossary ? withBlocksAdded(pkg, pending) : withNewGlossary(pkg, pending);
  const next = withPromptRelationships(written, pending);
  for (const [name, part] of next.parts) {
    if (pkg.parts.get(name) !== part) touched.add(name);
  }

  return next;
}

/**
 * Whether the glossary can keep each relationship id `prompt` names under that id; if it can,
 * `claimed` records the ids for the prompts after it. Ids are per part (OPC), and a restore puts
 * the block back where its ids already resolve, so an id must name the same relationship in the
 * glossary as in the part that showed the prompt: one the glossary or an earlier prompt holds for
 * another target fails.
 */
function keepsRelationships(
  pkg: OoxmlPackage,
  glossary: string | undefined,
  prompt: RetainedPrompt,
  claimed: Map<string, string>,
  later?: LaterRelationships
): boolean {
  const named = [...relationshipIdsIn(prompt.nodes)].map(
    (id) => [id, relationshipKey(pkg, prompt.owner, id, later)] as const
  );
  for (const [id, key] of named) {
    const held =
      claimed.get(id) ??
      (glossary !== undefined && relationshipOf(pkg, glossary, id) !== undefined
        ? relationshipKey(pkg, glossary, id)
        : undefined);
    if (held !== undefined && held !== key) {
      return false;
    }
  }

  for (const [id, key] of named) {
    claimed.set(id, key);
  }

  return true;
}

/**
 * What relationship `id` of `owner` names: its type, its mode and its target, an internal one as
 * the part it resolves to, written or written `later`. An id that names none is the same only in
 * that part.
 */
function relationshipKey(
  pkg: OoxmlPackage,
  owner: string,
  id: string,
  later?: LaterRelationships
): string {
  const record = relationshipOf(pkg, owner, id) ?? later?.(owner, id);
  if (!record) {
    return `none ${owner} ${id}`;
  }

  const resolved =
    record.targetMode === 'External' ? null : resolveInternalTarget(owner, record.rawTarget);
  const target = resolved?.ok ? resolved.partName : record.rawTarget;
  return JSON.stringify([record.type, record.targetMode, target]);
}

/**
 * `pkg` with each relationship the kept prompts name copied from the part that showed them to
 * the glossary, under the same id. Ids are per part (OPC), so a link or a picture in a block
 * resolves in the glossary's own relationships, and a restore puts the block back where the id
 * already resolves. An id the glossary already holds (the same relationship,
 * `keepsRelationships`), or the part does not, stays as it is. The room calls this again once it
 * has written its own relationships.
 */
export function withPromptRelationships(
  pkg: OoxmlPackage,
  prompts: readonly RetainedPrompt[]
): OoxmlPackage {
  const glossary = glossaryPartOf(pkg);
  if (!glossary) {
    return pkg;
  }

  let next = pkg;
  for (const prompt of prompts) {
    for (const id of relationshipIdsIn(prompt.nodes)) {
      const record = relationshipOf(next, prompt.owner, id);
      if (record && relationshipOf(next, glossary.name, id) === undefined) {
        next = withCopiedRelationship(next, glossary.name, record);
      }
    }
  }

  return next;
}

/** The relationship `id` of `owner`, internal or external, or undefined. */
function relationshipOf(
  pkg: OoxmlPackage,
  owner: string,
  id: string
): Omit<RelationshipRecord, 'order'> | undefined {
  const record = relationshipsOf(pkg, owner).find((entry) => entry.id === id);
  if (record) {
    return record;
  }

  const external = pkg.externalTargets.find(
    (entry) => entry.ownerPart === owner && entry.id === id
  );
  return external === undefined
    ? undefined
    : {
        ownerPart: owner,
        id,
        type: external.type,
        rawTarget: external.rawTarget,
        targetMode: 'External',
      };
}

/**
 * `pkg` with `record` added to `owner`'s relationships under its own id, an internal target
 * pointing at the same part from `owner`, or `pkg` itself when it cannot be written.
 */
function withCopiedRelationship(
  pkg: OoxmlPackage,
  owner: string,
  record: Omit<RelationshipRecord, 'order'>
): OoxmlPackage {
  const resolved =
    record.targetMode === 'External'
      ? null
      : resolveInternalTarget(record.ownerPart, record.rawTarget);
  if (resolved !== null && !resolved.ok) {
    return pkg;
  }

  const rawTarget = resolved === null ? record.rawTarget : relativeTarget(owner, resolved.partName);
  const prepared = withRelationshipsPartFor(pkg, owner);
  const copied = withRelationshipRecord(prepared, { ...record, ownerPart: owner, rawTarget });
  return copied.ok ? copied.pkg : pkg;
}
