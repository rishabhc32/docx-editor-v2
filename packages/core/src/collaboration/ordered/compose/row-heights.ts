// Word's anchor for a pending row height with no row record (D17).

import type { OoxmlElement, OoxmlNode } from '../../../store/package/ooxml-tree.ts';
import {
  unchangedRecord,
  wordHeightRow,
} from '../../../store/store/revision-table-implicit-height.ts';
import {
  recordedGrid,
  rowHeightAnchorEdits,
} from '../../../store/store/revision-table-row-anchor.ts';
import { inserter, statusOf } from '../model/document.ts';
import { REVISION_ROLE } from '../model/revision-ids.ts';
import type { OrderedItem, OrderedPropertyRecord } from '../model/types.ts';
import { attributeOf, childNamed, isWml, withChildren, wmlAttribute } from '../ooxml-nodes.ts';
import type { ComposeContext } from './context.ts';

/**
 * The pending record of the height the row shows with no row record, if any. A height of the
 * row's own insertion is part of it: Word writes it with no anchor.
 */
export function pendingHeightOf(
  ctx: ComposeContext,
  open: OrderedItem
): OrderedPropertyRecord | undefined {
  if (ctx.options.pending === 'reject') return undefined;
  for (const p of open.props)
    if (
      p.kind === 'element' &&
      p.target === 'trPr' &&
      p.untracked === true &&
      p.element !== null &&
      childNamed(p.element, 'trHeight') !== undefined &&
      statusOf(ctx.doc, p.suggestion) === 'pending' &&
      p.suggestion !== inserter(ctx.doc, open)
    )
      return p;
  return undefined;
}

/**
 * The table `open` with each row of `heights` (row id to its height record) on its own anchor,
 * when needed. On a row with no `w:trPr`, Word writes the height with no `w:trPrChange` and
 * anchors it on the table's one unchanged `w:tblPrChange` (the first author's, which a later
 * author's height shares); that record comes from the suggestion's own `w:tblPr` record. When the
 * table holds no such record (its author's change was decided), the height leans on its row's
 * own: a `w:tblPrEx` that holds the table's properties, with an unchanged `w:tblPrExChange` of
 * the height's author, and a `w:tblGridChange` on the grid (Word for Mac,
 * `store/__tests__/fixtures/word-row-height-authors.ts`). This writes the row's, as the engine's
 * decision does (`store/store/revision-table-row-anchor.ts`), on a row Word's form reads as the
 * height (`wordHeightRow`): on another (a row with a record of its own, a cell with none), a
 * load would read the anchor as a record of the row. A height made before the table's record
 * keeps its row's own, as the engine leaves a row its write did not change (`leansOn`). A table
 * record that holds the table unchanged with no grid record beside it is the anchor still
 * (`withAnchorGrid`).
 */
export function withRowHeightAnchors(
  ctx: ComposeContext,
  table: OoxmlNode,
  open: OrderedItem,
  heights: ReadonlyMap<string, OrderedPropertyRecord> | undefined
): OoxmlNode {
  if (!heights || heights.size === 0 || table.kind === 'textValue') return table;
  const tblPr = childNamed(table, 'tblPr');
  const record = tblPr && unchangedRecord(tblPr, 'tblPrChange');
  const recordSeq = record && firstSeqOf(ctx, open, record);
  let current: OoxmlElement = table;
  for (const [rowId, height] of heights) {
    const row = current.children.find((c) => c.id === rowId);
    if (!row || row.kind === 'textValue') continue;
    const { suggestion } = height;

    // A height made before the table's record keeps its row's own
    if (record && leansOn(ctx, height, record, recordSeq)) continue;

    // A row that holds its own anchor already (a file's, or one this suggestion wrote)
    const exceptions = childNamed(row, 'tblPrEx');
    if (exceptions && childNamed(exceptions, 'tblPrExChange')) continue;
    const role = REVISION_ROLE.tableProperties;
    const edits = rowHeightAnchorEdits(current, row, ctx.attribution(suggestion), ctx.mint, () =>
      ctx.revisionId(suggestion, role)
    );
    const marked = edits.row.children.map((child) =>
      child.kind !== 'textValue' && isWml(child, 'tblPrEx')
        ? withChildren(child, ctx.withRecordAttributes(child.children, suggestion, role))
        : child
    );

    // The row holds its own anchor now, so Word reads its height by the row alone
    const anchoredRow = withChildren(edits.row, marked);
    if (wordHeightRow(anchoredRow, undefined) === undefined) {
      continue;
    }

    current = withChildren(
      current,
      current.children.map((child) => {
        if (child.id === rowId) {
          return anchoredRow;
        }

        return edits.grid && child.kind !== 'textValue' && isWml(child, 'tblGrid')
          ? edits.grid
          : child;
      })
    );
  }

  return record ? withAnchorGrid(ctx, current, record) : current;
}

/**
 * Whether `height` leans on the table's record: its suggestion wrote it, or it was made after it
 * (`seq`, the room's order, which a load takes from the file's form: a height on its row's own
 * record comes first). Dates cannot tell: they are to the second in a room, to the minute in
 * Word, and Word leans a later height at the record's minute.
 */
function leansOn(
  ctx: ComposeContext,
  height: OrderedPropertyRecord,
  record: OoxmlElement,
  recordSeq: number | undefined
): boolean {
  const id = ctx.revisionId(height.suggestion, REVISION_ROLE.tableProperties);
  return attributeOf(record, 'id') === id || recordSeq === undefined || height.seq > recordSeq;
}

/** The `seq` of the first `w:tblPr` record of the suggestion whose `w:id` `record` holds. */
function firstSeqOf(
  ctx: ComposeContext,
  open: OrderedItem,
  record: OoxmlElement
): number | undefined {
  const id = attributeOf(record, 'id');
  let first: number | undefined;
  for (const p of open.props)
    if (
      p.target === 'tblPr' &&
      ctx.revisionId(p.suggestion, REVISION_ROLE.tableProperties) === id &&
      (first === undefined || p.seq < first)
    )
      first = p.seq;
  return first;
}

/**
 * The table with a grid record beside its unchanged `w:tblPrChange`, `record`, under its `w:id`,
 * when the grid holds none: Word's anchor for the heights. The engine wrote the record over a
 * grid that held a row anchor's record, so the change kept none; that row's height may be
 * decided since. Later heights' row anchors beside a whole table anchor would read as the
 * table's on a reopen.
 */
function withAnchorGrid(
  ctx: ComposeContext,
  table: OoxmlElement,
  record: OoxmlElement
): OoxmlElement {
  const id = attributeOf(record, 'id');
  const grid =
    id === undefined ? undefined : recordedGrid(table, () => wmlAttribute('id', id), ctx.mint);
  if (!grid) {
    return table;
  }

  return withChildren(
    table,
    table.children.map((child) =>
      child.kind !== 'textValue' && isWml(child, 'tblGrid') ? grid : child
    )
  );
}
