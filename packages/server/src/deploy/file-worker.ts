import { readFile } from 'node:fs/promises'
import { loadFonts } from '@office/draw'
import { workerData } from 'node:worker_threads'
import { Effect, Schema } from 'effect'
import { address, refuse } from '@office/core'
import { pdfPages } from './pdf-pages.ts'
import { pdfReading } from './pdf-reading.ts'
import { registryOf } from '../artifacts/registry.ts'
import { Workbench, type TaskName, type Tasks } from '../artifacts/workbench.ts'
import { picturePainter } from '../pictures/painter.ts'
import { joinedTypes } from './joined-types.ts'
import { rustEngineAt } from './rust-engine.ts'
import { workFor } from './work-for.ts'

function usesPdf(input: Tasks[TaskName]['takes']): boolean {
  if ('type' in input) return input.type === 'pdf' || (input.from.kind === 'copy' && input.from.of.type === 'pdf')
  if ('of' in input) return input.of.type === 'pdf'
  return 'before' in input && (input.before.type === 'pdf' || input.after.type === 'pdf')
}

workFor((report) =>
  Effect.gen(function* () {
    const given = Schema.decodeUnknownSync(
      Schema.Struct({
        fontFolder: address(),
        pdfiumFile: address(),
        rustEngine: Schema.optional(Schema.Union([Schema.String, Schema.Literal(false)])),
      }),
    )(workerData)
    const fontFolder = new URL(given.fontFolder)
    const office = yield* joinedTypes(fontFolder, undefined, yield* rustEngineAt(given.rustEngine)),
      painter = yield* picturePainter(fontFolder)
    const defaults = new Workbench(registryOf(office), painter, report, () => {
      Bun.gc(true)
    })
    let pages: Workbench | undefined
    return {
      carryOut(task) {
        return Effect.gen(function* () {
          if (usesPdf(task.takes)) {
            const input = task.takes
            if (
              task.pdfPages !== true ||
              ('type' in input &&
                (input.type !== 'pdf' || (input.from.kind === 'copy' && input.from.of.type !== 'pdf'))) ||
              ('before' in input && (input.before.type !== 'pdf' || input.after.type !== 'pdf'))
            )
              return refuse('unsupported', 'Use an installed PDF for this operation')
            if (pages === undefined) {
              const fonts = yield* outside(() =>
                loadFonts((file) => readFile(new URL(file, fontFolder)), ['Liberation Mono']),
              )
              pages = new Workbench(
                registryOf([pdfPages(fonts, yield* pdfReading(given.pdfiumFile, fontFolder))]),
                painter,
                report,
              )
            }
            return yield* pages.carryOut(task)
          }
          return yield* defaults.carryOut(task)
        })
      },
    }
  }),
)
