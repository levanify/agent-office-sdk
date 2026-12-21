import { workerData } from 'node:worker_threads'
import { z } from 'zod'
import { refuse } from '@office/core'
import { boardFrames } from './board-frames.ts'
import { registryOf } from '../artifacts/open-file.ts'
import { Workbench, type TaskName, type Tasks } from '../artifacts/workbench.ts'
import { picturePainter } from '../pictures/painter.ts'
import { joinedTypes } from './joined-types.ts'
import { workFor } from './work-for.ts'

function usesBoard(input: Tasks[TaskName]['takes']): boolean {
  if ('type' in input) return input.type === 'board' || (input.from.kind === 'copy' && input.from.of.type === 'board')
  if ('of' in input) return input.of.type === 'board'
  return 'before' in input && (input.before.type === 'board' || input.after.type === 'board')
}

workFor(async (report) => {
  const fontFolder = new URL(z.object({ fontFolder: z.url() }).parse(workerData).fontFolder)
  const office = await joinedTypes(fontFolder),
    painter = await picturePainter(fontFolder)
  const defaults = new Workbench(registryOf(office), painter, report)
  let extended: Workbench | undefined
  return {
    async carryOut(task) {
      if (!usesBoard(task.takes)) return defaults.carryOut(task)
      if (task.boardFrames !== true) return refuse('unsupported', 'Install the Board frame provider to use a Board')
      extended ??= new Workbench(registryOf([boardFrames()]), painter, report)
      return extended.carryOut(task)
    },
  }
})
