// Two people's columns side by side, with real editors and one room: new columns, and a new or
// struck column after another person's struck column. The organiser decides each column alone,
// both ways and in either order, as the editor alone decides it; every copy shows the same, and
// the remaining column keeps its card.
//
// The engine once refused a decision whose removed cell gives its width to another person's
// pending new or struck cell (`incomplete-group`): it planned that cell's own insertion or
// deletion with the decision. A decision gives the width to the cell before, as Word decides a
// `w:cellIns` or a `w:cellDel`, and that cell's own revision stays its own decision.

import { afterEach, describe, expect, test } from 'bun:test';
import { suggestionsOnlyPolicy } from '../../room/suggestions-only.ts';
import {
  closeAll,
  join,
  localRoom,
  ORGANISER,
  settle,
  surface,
  type Editor,
  type Person,
} from './editor-harness.ts';
import { reviewTestModule } from './review-module.ts';
import {
  alone,
  caretIn,
  comparedBody,
  converged,
  firstRowWidths,
  TABLE_FILE,
  tableCommand,
} from './tables-harness.ts';

afterEach(closeAll);

const review = reviewTestModule();
type Decision = 'accept' | 'reject';

/** The key of `author`'s column card in an editor's review list. */
const columnCard = (editor: Editor, author: string): string =>
  editor.getReviewItems().find((card) => card.kind === 'revision' && card.item.author === author)
    ?.key ?? '';

/** Accept or reject `author`'s column card on an editor. */
const decideColumn = (editor: Editor, author: string, decision: Decision): void => {
  const key = columnCard(editor, author);
  expect(key).not.toBe('');
  const done = decision === 'accept' ? editor.acceptReviewItem(key) : editor.rejectReviewItem(key);
  expect(done.ok).toBe(true);
};

/** A table command at the caret in the cell that holds `text`. */
const commandIn = (person: Person, text: string, command: Readonly<Record<string, unknown>>) => {
  caretIn(person, text);
  return tableCommand(person, command);
};
const right = { type: 'insertColumn', where: 'right' } as const;
const left = { type: 'insertColumn', where: 'left' } as const;
const remove = { type: 'deleteColumn' } as const;

/**
 * Two suggested columns, in order. Ana's column right of "Fee", then Ben's right of "Fee" (it
 * takes its width from "Fee" and sits before Ana's cell) or a column left of "Rate", the
 * organiser's or Ben's (it takes half of Ana's cell and sits after it). Ben strikes the "Rate"
 * column, then Ana's column right of it takes half of Ben's struck cell, or Ana strikes the
 * "Total" column after it.
 */
const shapes = [
  {
    name: "a party's column before another party's new cell",
    other: 'Ben',
    steps: [
      { by: 'Ana', run: (p: Person) => commandIn(p, 'Fee', right) },
      { by: 'Ben', run: (p: Person) => commandIn(p, 'Fee', right) },
    ],
    suggested: [750, 750, 1500, 3000, 3000],
  },
  {
    name: "the organiser's column after a party's new cell",
    other: 'Olive',
    steps: [
      { by: 'Ana', run: (p: Person) => commandIn(p, 'Fee', right) },
      { by: 'Olive', run: (p: Person) => commandIn(p, 'Rate', left) },
    ],
    suggested: [1500, 750, 750, 3000, 3000],
  },
  {
    name: "a party's column after another party's new cell",
    other: 'Ben',
    steps: [
      { by: 'Ana', run: (p: Person) => commandIn(p, 'Fee', right) },
      { by: 'Ben', run: (p: Person) => commandIn(p, 'Rate', left) },
    ],
    suggested: [1500, 750, 750, 3000, 3000],
  },
  {
    name: "a party's new column after another party's struck cell",
    other: 'Ben',
    steps: [
      { by: 'Ben', run: (p: Person) => commandIn(p, 'Rate', remove) },
      { by: 'Ana', run: (p: Person) => commandIn(p, 'Rate', right) },
    ],
    suggested: [3000, 1500, 1500, 3000],
  },
  {
    name: "a party's struck column after another party's struck cell",
    other: 'Ben',
    steps: [
      { by: 'Ben', run: (p: Person) => commandIn(p, 'Rate', remove) },
      { by: 'Ana', run: (p: Person) => commandIn(p, 'Total', remove) },
    ],
    suggested: [3000, 3000, 3000],
  },
] as const;

for (const shape of shapes) {
  describe(shape.name, () => {
    for (const first of ['Ana', shape.other] as const) {
      for (const decision of ['accept', 'reject'] as const) {
        const then: Decision = decision === 'accept' ? 'reject' : 'accept';
        test(`the organiser ${decision}s ${first}'s column alone, then ${then}s the other`, async () => {
          const room = localRoom(TABLE_FILE, { policy: suggestionsOnlyPolicy() });
          const ana = await join(room, 'Ana', { wordFile: TABLE_FILE, review });
          const ben = await join(room, 'Ben', { wordFile: TABLE_FILE, review });
          const olive = await join(room, 'Olive', {
            wordFile: TABLE_FILE,
            mode: 'suggesting',
            login: ORGANISER,
            review,
          });
          const people = { Ana: ana, Ben: ben, Olive: olive };

          ana.editor.setMode('suggesting');
          ben.editor.setMode('suggesting');
          for (const step of shape.steps) {
            expect(step.run(people[step.by]).ok).toBe(true);
            await settle();
          }
          converged(room, ana, ben, olive);
          expect(firstRowWidths(olive)).toEqual([...shape.suggested]);

          const other = first === 'Ana' ? shape.other : 'Ana';
          const suggested = new Uint8Array(await olive.editor.save());
          const once = alone({ author: 'Olive', mode: 'edit', review, file: suggested }, (_, e) =>
            decideColumn(e, first, decision)
          );
          decideColumn(olive.editor, first, decision);
          await settle();
          converged(room, ana, ben, olive);
          expect(comparedBody(surface(olive).session.part())).toBe(once);
          expect(columnCard(olive.editor, first)).toBe('');
          expect(columnCard(olive.editor, other)).not.toBe('');

          const twice = alone(
            { author: 'Olive', mode: 'edit', review, file: suggested },
            (_, e) => {
              decideColumn(e, first, decision);
              decideColumn(e, other, then);
            }
          );
          decideColumn(olive.editor, other, then);
          await settle();
          converged(room, ana, ben, olive);
          expect(comparedBody(surface(olive).session.part())).toBe(twice);
          expect(olive.editor.getReviewItems().filter((card) => card.kind === 'revision')).toEqual(
            []
          );
        });
      }
    }
  });
}
