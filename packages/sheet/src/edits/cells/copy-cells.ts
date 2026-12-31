import { taking, defineEdit, isRefusal, listOf, placeFrom, record, refuse, UserText } from '@office/core'
import { Schema } from 'effect'
import { blockedPaste } from '../../calculator/checked-paste.ts'
import { hereOf, within } from '../../changing/edit-parts.ts'
import { LinksMayGo, OldIsFine, RangeAddress } from '../../changing/inputs.ts'
import { words } from '../../changing/lasting.ts'
import { mayGo, writtenOn } from '../../changing/cited-again.ts'
import { seedFrom } from '../../changing/new-keys.ts'
import { partsArrive, whyNotArrive } from '../../changing/parts-arrive.ts'
import { usesTaken, whyNotTaken } from '../../changing/became-values.ts'
import { copied } from '../../changing/copied.ts'
import { paste, Pasted } from '../../changing/paste.ts'
import { saysNo } from '../../changing/refusing.ts'
import { growOnlyWholeRules } from '../../changing/rules-beside-a-paste.ts'
import { coming, Touches } from '../../changing/touching.ts'
import { locate } from '../../changing/where.ts'
import { whyNotCopyParts } from '../../changing/copy-permissions.ts'
import { whyNotWrite, pasteReasons } from '../../changing/writing.ts'
import { boxIn } from '../../model/boxes.ts'
import { Area } from '../../model/cell.ts'
import { SheetId } from '../../model/ids.ts'
import type { Workbook } from '../../model/open-workbook.ts'
import type { WorkbookReader } from '../../model/workbook.ts'
import { undoable } from '../undo/put-back.ts'

export const copyCells = defineEdit<WorkbookReader, Workbook>()({
  name: 'copyCells',
  version: 1,
  role: 'editor',
  says: 'Copy cells to another place. Formulas shift, as in Excel. Copy values onto themselves to turn formulas into numbers',
  input: taking({
    from: RangeAddress,
    validate: Schema.optional(Schema.Boolean),
    to: RangeAddress.annotate({ description: 'Start cell, such as Revenue!C12. Larger ranges repeat the copy' }),
    what: Schema.optional(Schema.Literals(['everything', 'values', 'formulas', 'formats'])),
    swap: Schema.optional(Schema.Boolean.annotate({ description: 'Rows become columns' })),
    skipBlanks: Schema.optional(Schema.Boolean),
    visibleOnly: Schema.optional(Schema.Boolean),
    combine: Schema.optional(
      Schema.Literals(['add', 'subtract', 'multiply', 'divide']).annotate({
        description: 'Work the copied numbers into the ones that are there',
      }),
    ),
    linksMayGo: LinksMayGo,
    oldIsFine: OldIsFine,
  }),
  stored: record({
    from: SheetId,
    area: Area,
    pasted: Pasted,
    frozen: Schema.Boolean,
    oldIsFine: Schema.optional(Schema.Boolean),
    bring: Schema.optional(
      record({ seed: UserText, rules: Schema.Boolean, notes: Schema.Boolean, blocks: listOf(Area) }),
    ),
  }),
  refuses: pasteReasons,
  resolve: (book, input, { ids, later }) => {
    const source = locate(book, input.from),
      target = locate(book, input.to),
      { what = 'everything' } = input
    if (isRefusal(source)) return source
    if (isRefusal(target)) return target
    const made = copied(book, source, target, { ...input, what }, later)
    if (isRefusal(made)) return made
    const blocked = input.validate === true ? blockedPaste(book, target.sheet, made.pasted.writes) : undefined
    if (blocked !== undefined) return refuse('invalid', blocked)
    const whole = what === 'everything' || what === 'formats',
      plain =
        input.swap !== true && input.combine === undefined && input.skipBlanks !== true && input.visibleOnly !== true
    return {
      from: source.sheet.id,
      area: source.area,
      frozen: made.pasted.taken !== undefined,
      pasted: { ...made.pasted, ...mayGo(book, input.linksMayGo, writtenOn(target.sheet, made.pasted.writes), later) },
      ...(input.oldIsFine === true ? { oldIsFine: true } : {}),
      ...(whole && plain && !made.onItself
        ? { bring: { seed: words(seedFrom(ids)), rules: true, notes: what === 'everything', blocks: made.blocks } }
        : {}),
    }
  },
  check: (book, { from, area, pasted, frozen, oldIsFine, bring }) =>
    within(hereOf(book, from, area), 'The cells to copy', (here) =>
      saysNo(
        whyNotCopyParts(book, here, pasted, bring) ??
          whyNotArrive(book, here, pasted, bring) ??
          whyNotTaken(book, pasted.taken ?? (frozen ? [{ sheet: from, area }] : undefined), oldIsFine === true) ??
          whyNotWrite(book, pasted.sheet, pasted.writes, {
            formats: pasted.looks?.cells,
            linksMayGo: pasted.writes.length === 0 ? true : pasted.linksMayGo,
          }),
      ),
    ),
  touches: (book, { from, area, pasted, bring }) => {
    const touches = new Touches(book),
      here = hereOf(book, from, area),
      sheet = book.sheet(pasted.sheet)
    if (here !== undefined)
      for (const what of ['content', 'meaning', 'existence'] as const)
        touches.boxes(here.sheet, [here.box], 'uses', what)
    if (here !== undefined && bring !== undefined) {
      touches.boxes(here.sheet, [here.box], 'uses', 'format')
      touches.linksAndRules(here.sheet, [here.box], 'uses')
      if (bring.notes) touches.notes(here.sheet, [here.box], 'uses')
    }
    touches.contents(
      pasted.sheet,
      pasted.writes.map((w) => coming(w.row, w.column, w.content)),
      'may grow',
    )
    if (sheet !== undefined) touches.looks(sheet, pasted.looks)
    usesTaken(touches, book, pasted.taken)
    if (sheet !== undefined && bring !== undefined) {
      const boxes = bring.blocks.flatMap((b) => boxIn(sheet, b) ?? [])
      touches.boxes(sheet, boxes, 'writes', 'format')
      touches.linksAndRules(sheet, boxes)
      if (bring.notes) touches.notes(sheet, boxes)
      touches.boxes(sheet, boxes, 'uses', 'existence')
    }
    return touches.done({ uses: placeFrom(from), what: 'existence' })
  },
  apply: (book, { from, area, pasted, bring }) =>
    undoable(book, (to) => {
      const here = hereOf(book, from, area),
        there = book.sheet(pasted.sheet),
        rulesBefore = there?.parts.formatRules ?? []
      for (const [n, block] of (bring?.blocks ?? []).entries()) {
        const box = there === undefined ? undefined : boxIn(there, block)
        if (here !== undefined && box !== undefined && bring !== undefined)
          partsArrive(
            to,
            {
              from,
              to: pasted.sheet,
              source: here.box,
              rows: box.fromRow - here.box.fromRow,
              columns: box.fromColumn - here.box.fromColumn,
              seed: `${bring.seed}x${n}x`,
            },
            bring,
          )
      }
      growOnlyWholeRules(to, pasted.sheet, rulesBefore, () => {
        paste(to, pasted)
      })
    }),
  example: { from: 'Revenue!C3:C12', to: 'Revenue!D3' },
})
