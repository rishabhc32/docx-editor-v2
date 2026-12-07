// Row heights with real editors and one room, against the editor alone (D14, D17). Ana and Ben
// drag a row height each, the organiser rejects Ana's, so Ben's height takes its own row record,
// and Ana or Ben drags row 1 again: the table takes its one record again. The editor alone leaves
// Ben's row as it was, record and change, and the room does too: the same cards, heights and
// records, after an undo of the last height and after each decision, live and on the saved file
// opened in a new room. Also when every step is at one minute, as a room's dates often tie.

import { afterEach, describe, expect, setSystemTime, test } from 'bun:test';
import { createDocxEditor } from '../../../../editor/docx-editor.ts';
import { serializeOoxmlPart } from '../../../../store/package/ooxml-serialize.ts';
import { planTableRowHeightResize } from '../../../../editor/table-command-plan.ts';
import {
  findTableOccurrence,
  tableRowOccurrenceTargetFrom,
} from '../../../../layout/table-interaction-targets.ts';
import { suggestionsOnlyPolicy } from '../../room/suggestions-only.ts';
import { wordMeaning } from '../fold-check.ts';
import { closeAll, join, localRoom, ORGANISER, settle } from './editor-harness.ts';
import { reviewTestModule } from './review-module.ts';
import {
  caretInSurface,
  commandOn,
  comparedBody,
  converged,
  TABLE_FILE,
  tableIdsIn,
  type Surface,
} from './tables-harness.ts';

afterEach(() => {
  closeAll();
  setSystemTime();
});

const review = reviewTestModule();
type Editor = ReturnType<typeof createDocxEditor>;

/** The room's clock and the editor alone's: a minute between steps, or one minute for all. */
let clock = 0;
let tied = false;
function minute(m: number): void {
  clock = Date.UTC(2026, 9, 28, 10, tied ? 1 : m);
  setSystemTime(new Date(clock));
}

/**
 * Drag the divider under table row `index` to `heightTwips`, as the editor's pointer does: whether
 * the editor took it.
 */
function dragRow(s: Surface, index: number, heightTwips: number): boolean {
  const layout = s.layout();
  const { table, rows } = tableIdsIn(s.session.part().root);
  const ref = findTableOccurrence(layout, table, rows[index]!, false);
  if (!ref) throw new Error('no row occurrence');
  const state = s.state();
  const plan = planTableRowHeightResize(
    {
      part: s.session.part(),
      layout,
      storeRevision: s.session.packageRevision(),
      selection: state.selection,
      cellSelection: state.cellSelection,
      themeColors: s.session.documentThemeColors(),
      editable: true,
      viewing: false,
    },
    tableRowOccurrenceTargetFrom(layout.revision, ref),
    heightTwips
  );
  return s.applyTableCommandPlan(plan).ok;
}

/**
 * What an editor shows: its cards, the heights, the rows' table exceptions, and the table's
 * records by author and minute.
 */
function shown(editor: Editor) {
  const part = editor.surface!.session.part();
  const xml = comparedBody(part);
  const records = /<w:(tblPrChange|tblGridChange|tblPrExChange|tcPrChange)\b([^>]*)>/g;
  return {
    cards: editor
      .getReviewItems()
      .flatMap((item) => (item.kind === 'revision' ? [`${item.author} ${item.date}`] : [])),
    heights: [...xml.matchAll(/<w:trHeight [^>]*w:val="(\d+)"/g)].map((m) => m[1]),
    exceptions: [...xml.matchAll(/<w:tblPrEx>(.*?)(?:<w:tblPrExChange|<\/w:tblPrEx>)/g)].map(
      (m) => m[1]
    ),
    records: [...serializeOoxmlPart(part).matchAll(records)].map(([, name, attributes]) => {
      const author = / w:author="([^"]*)"/.exec(attributes!)?.[1];
      const minute = / w:date="[^"]*T10:(\d\d)/.exec(attributes!)?.[1];
      return author === undefined ? name! : `${name} ${author} ${minute}`;
    }),
  };
}

/** The key of card `index`, from the end when negative. */
const cardKey = (editor: Editor, index: number): string =>
  editor
    .getReviewItems()
    .filter((item) => item.kind === 'revision')
    .at(index)!.key;

type Name = 'Ana' | 'Ben' | 'Olive';

/**
 * One person's step: `direct` for the organiser's edit with no suggestion, `refused` for an edit
 * the editor refuses.
 */
interface Step {
  readonly who: Name;
  readonly direct?: boolean;
  readonly refused?: boolean;
  readonly act: (editor: Editor) => void;
}

const drag = (who: Name, index: number, height: number, direct?: boolean): Step => ({
  who,
  ...(direct ? { direct } : {}),
  act: (editor) => expect(dragRow(editor.surface!, index, height)).toBe(true),
});

/** A drag the editor refuses: a party's over another person's pending height. */
const refusedDrag = (who: Name, index: number, height: number): Step => ({
  who,
  refused: true,
  act: (editor) => expect(dragRow(editor.surface!, index, height)).toBe(false),
});
const align = (who: Name): Step => ({
  who,
  act: (editor) => {
    caretInSurface(editor.surface!, 'Fee');
    const command = { type: 'setTableProperties', justification: 'center' };
    expect(commandOn(editor.surface!, command).ok).toBe(true);
  },
});
const undo = (who: Name): Step => ({ who, act: (editor) => void editor.exec({ type: 'undo' }) });
const decide = (action: 'accept' | 'reject', index: number): Step => ({
  who: 'Olive',
  act: (editor) => {
    const key = cardKey(editor, index);
    const result =
      action === 'accept' ? editor.acceptReviewItem(key) : editor.rejectReviewItem(key);
    expect(result.ok).toBe(true);
  },
});
const decideAll = (action: 'accept' | 'reject'): Step => ({
  who: 'Olive',
  act: (editor) =>
    expect(editor.exec({ type: 'resolveAllReviewChanges', action, scope: 'document' }).ok).toBe(
      true
    ),
});

/** Ana's and Ben's heights, the organiser's reject of Ana's, then `last`'s height on row 1. */
const heights = (last: 'Ana' | 'Ben'): Step[] => [
  drag('Ana', 0, 600),
  drag('Ben', 1, 700),
  decide('reject', 0),
  drag(last, 0, 800),
];

/** Steps after the heights, by `who`, the last step's author. */
const FOLLOW_UPS: Readonly<Record<string, (who: Name) => Step[]>> = {
  none: () => [],
  'an undo of the last step': (who) => [undo(who)],
  'an accept of the first card': () => [decide('accept', 0)],
  'a reject of the first card': () => [decide('reject', 0)],
  'Accept All': () => [decideAll('accept')],
  'Reject All': () => [decideAll('reject')],
};

/** The editor alone: one editor, each step under its person's name, a minute apart. */
function alone(steps: readonly Step[]): Editor {
  const container = document.createElement('div');
  document.body.append(container);
  const editor = createDocxEditor({
    container,
    document: TABLE_FILE,
    author: 'Ana',
    mode: 'suggesting',
    modules: [review],
  });
  steps.forEach((step, index) => {
    minute(index + 1);
    editor.setAuthor(step.who);
    if (step.direct) editor.exec({ type: 'setEditingMode', mode: 'editing' });
    step.act(editor);
    if (step.direct) editor.exec({ type: 'setEditingMode', mode: 'suggesting' });
  });
  return editor;
}

/** The editor alone's file, opened again. */
async function aloneReopened(editor: Editor): Promise<Editor> {
  const bytes = new Uint8Array(await editor.save());
  const container = document.createElement('div');
  document.body.append(container);
  return createDocxEditor({ container, document: bytes, author: 'Olive', modules: [review] });
}

async function seats(file = TABLE_FILE) {
  const room = localRoom(file, { policy: suggestionsOnlyPolicy(), now: () => clock });
  const ana = await join(room, 'Ana', { wordFile: file, review });
  const ben = await join(room, 'Ben', { wordFile: file, review });
  const login = ORGANISER;
  const olive = await join(room, 'Olive', { wordFile: file, mode: 'edit', login, review });
  return { room, ana, ben, olive };
}

/** The same steps in a room: Ana and Ben are parties, Olive the organiser. */
async function inRoom(steps: readonly Step[]) {
  const seated = await seats();
  const people = { Ana: seated.ana, Ben: seated.ben, Olive: seated.olive };
  for (const [index, step] of steps.entries()) {
    minute(index + 1);
    const person = people[step.who];
    step.act(person.editor);
    await settle();

    // The engine's refusal, as in the editor alone: the room hears of none
    if (step.refused) {
      expect(person.refusals.splice(0)).toEqual([
        {
          code: 'ordered-refused',
          reason: 'engine-refused',
          detail: 'setTableRowHeight: unsupported-revision',
        },
      ]);
    }
  }

  converged(seated.room, seated.ana, seated.ben, seated.olive);
  return seated;
}

/** The room shows what the editor alone shows after `steps`, live and on its saved file. */
async function checkSteps(steps: readonly Step[]): Promise<void> {
  const editor = alone(steps);
  const expected = shown(editor);
  const expectedAgain = shown(await aloneReopened(editor));
  editor.destroy();

  const live = await inRoom(steps);
  expect(shown(live.olive.editor)).toEqual(expected);
  const saved = new Uint8Array(await live.ana.editor.save());
  closeAll();

  const reopened = await seats(saved);
  converged(reopened.room, reopened.ana, reopened.ben, reopened.olive);
  expect(shown(reopened.olive.editor)).toEqual(expectedAgain);
  const resaved = new Uint8Array(await reopened.ben.editor.save());
  expect(wordMeaning(resaved)).toEqual(wordMeaning(saved));
}

describe('a second height beside a height on its own row record', () => {
  for (const [timing, atOne] of [
    ['a minute apart', false],
    ['at one minute', true],
  ] as const)
    for (const last of ['Ana', 'Ben'] as const)
      for (const [name, followUp] of Object.entries(FOLLOW_UPS))
        test(`${timing}, ${last}'s height, then ${name}: the room shows what the editor alone shows`, async () => {
          tied = atOne;
          await checkSteps([...heights(last), ...followUp(last)]);
        });
});

// Ben's first height holds its own row record beside the table record of his second. A press on
// its row again leaves the room where the editor alone is: Ben's joins his change, and keeps the
// row record; the organiser's direct one shows at once and goes with a reject of Ben's height, as
// Word keeps one record; Ana's is refused, as the engine refuses it.
describe('a height on its own row record pressed again', () => {
  const PRESSES: Readonly<Record<string, Step>> = {
    "Ben's own": drag('Ben', 1, 900),
    "the organiser's direct": drag('Olive', 1, 900, true),
    "Ana's refused": refusedDrag('Ana', 1, 900),
  };
  for (const [press, step] of Object.entries(PRESSES))
    for (const [name, after] of Object.entries(FOLLOW_UPS))
      if (step.who !== 'Ana' || !name.includes('undo'))
        test(`${press} press, then ${name}: the room shows what the editor alone shows`, async () => {
          tied = false;
          await checkSteps([...heights('Ben'), step, ...after(step.who)]);
        });
});

// The organiser's direct height over a party's pending one goes with its reject, as the engine's
// reject takes the row's height away: on the table's record, and on the row's own.
describe("a direct height over another person's pending height", () => {
  const CASES: Readonly<Record<string, Step[]>> = {
    'on the table record': [drag('Ben', 1, 700), drag('Olive', 1, 900, true)],
    "leaning on another person's record": [
      drag('Ana', 0, 600),
      drag('Ben', 1, 700),
      drag('Olive', 1, 900, true),
    ],
    'on its own row record': [
      drag('Ana', 0, 600),
      drag('Ben', 1, 700),
      decide('reject', 0),
      drag('Olive', 1, 900, true),
    ],
  };
  for (const [name, steps] of Object.entries(CASES))
    for (const action of ['accept', 'reject'] as const)
      test(`${name}, then ${action} of Ben's card: the room shows what the editor alone shows`, async () => {
        tied = false;
        await checkSteps([...steps, decide(action, -1)]);
      });
});

// Ana's height after her own table alignment joins its card. The row's own anchor leaves the
// alignment to the table's record, so a reject gives the row back as it was, in the editor alone
// and in the room (`store/store/revision-table-row-anchor.ts`).
describe("a height after its author's own table alignment", () => {
  const steps = (): Step[] => [align('Ana'), drag('Ana', 1, 480)];
  for (const [name, followUp] of Object.entries(FOLLOW_UPS))
    test(`then ${name}: the room shows what the editor alone shows`, async () => {
      tied = false;
      await checkSteps([...steps(), ...followUp('Ana')]);
    });

  for (const [name, reject] of [
    ['a reject of the card', decide('reject', 0)],
    ['Reject All', decideAll('reject')],
  ] as const)
    test(`${name} in the editor alone leaves no height and no row exception`, () => {
      const editor = alone([...steps(), reject]);
      expect(shown(editor)).toEqual({ cards: [], heights: [], exceptions: [], records: [] });
      editor.destroy();
    });
});

// A party's own pending column lends widths with no change record, so the engine's write of a
// later height joins nothing there: each height keeps its own records and date, and the second
// leans on the table's record. The grid record keeps that record's `w:id`, live and on the saved
// file opened again.
describe("heights in rows of the same party's new column", () => {
  const column: Step = {
    who: 'Ben',
    act: (editor) => {
      caretInSurface(editor.surface!, 'Fee');
      expect(commandOn(editor.surface!, { type: 'insertColumn', where: 'left' }).ok).toBe(true);
    },
  };
  for (const [name, followUp] of Object.entries(FOLLOW_UPS))
    test(`Ben's column and two heights, then ${name}: the room shows what the editor alone shows`, async () => {
      tied = false;
      await checkSteps([column, drag('Ben', 1, 700), drag('Ben', 0, 800), ...followUp('Ben')]);
    });
});
