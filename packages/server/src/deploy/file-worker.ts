import { readFile } from 'node:fs/promises'
import { loadFonts } from '@office/draw'
import { workerData } from 'node:worker_threads'
import { z } from 'zod'
import { refuse } from '@office/core'
import { pdfPages } from './pdf-pages.ts'
import { contactTables } from './contact-tables.ts'
import { boardFrames } from './board-frames.ts'
import { registryOf } from '../artifacts/open-file.ts'
import { Workbench, type TaskName, type Tasks } from '../artifacts/workbench.ts'
import { picturePainter } from '../pictures/painter.ts'
import { joinedTypes } from './joined-types.ts'
import { workFor } from './work-for.ts'

function uses(kind: 'board' | 'records' | 'pdf', input: Tasks[TaskName]['takes']): boolean {
  if ('type' in input) return input.type === kind || (input.from.kind === 'copy' && input.from.of.type === kind)
  if ('of' in input) return input.of.type === kind
  return 'before' in input && (input.before.type === kind || input.after.type === kind)
}

workFor(async (report) => {
  const fontFolder = new URL(z.object({ fontFolder: z.url() }).parse(workerData).fontFolder)
  const office = await joinedTypes(fontFolder),
    painter = await picturePainter(fontFolder)
  const defaults = new Workbench(registryOf(office), painter, report)
  let boards: Workbench | undefined,
    tables: Workbench | undefined,
    scalars: Workbench | undefined,
    pages: Workbench | undefined,
    outlines: Workbench | undefined
  return {
    async carryOut(task) {
      if (uses('pdf', task.takes)) {
        const input = task.takes
        if (
          task.pdfPages !== true ||
          ('type' in input && (input.type !== 'pdf' || (input.from.kind === 'copy' && input.from.of.type !== 'pdf'))) ||
          ('before' in input && (input.before.type !== 'pdf' || input.after.type !== 'pdf'))
        )
          return refuse('unsupported', 'Use an installed PDF for this operation')
        if (pages === undefined) {
          const fonts = await loadFonts((file) => readFile(new URL(file, fontFolder)), ['Liberation Mono'])
          pages = new Workbench(registryOf([pdfPages(fonts)]), painter, report)
        }
        return pages.carryOut(task)
      }
      if (uses('records', task.takes)) {
        if (task.contactTables !== true || uses('board', task.takes))
          return refuse('unsupported', 'Use an installed contact table for this operation')
        if (task.scalarFields === true && task.recordOutlines === true) {
          outlines ??= new Workbench(
            registryOf([contactTables({ scalarFields: true, recordOutlines: true })]),
            painter,
            report,
          )
          return outlines.carryOut(task)
        }
        if (task.scalarFields === true) {
          scalars ??= new Workbench(registryOf([contactTables({ scalarFields: true })]), painter, report)
          return scalars.carryOut(task)
        }
        tables ??= new Workbench(registryOf([contactTables()]), painter, report)
        return tables.carryOut(task)
      }
      if (!uses('board', task.takes)) return defaults.carryOut(task)
      if (task.boardFrames !== true) return refuse('unsupported', 'Install the Board frame provider to use a Board')
      boards ??= new Workbench(registryOf([boardFrames({ layout: true, allow: () => true })]), painter, report)
      return boards.carryOut(task)
    },
  }
})
