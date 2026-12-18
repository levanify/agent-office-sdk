import { workerData } from 'node:worker_threads'
import { z } from 'zod'
import { registryOf } from '../artifacts/open-file.ts'
import { Workbench } from '../artifacts/workbench.ts'
import { picturePainter } from '../pictures/painter.ts'
import { joinedTypes } from './joined-types.ts'
import { workFor } from './work-for.ts'

workFor(async (report) => {
  const fontFolder = new URL(z.object({ fontFolder: z.url() }).parse(workerData).fontFolder)
  return new Workbench(registryOf(await joinedTypes(fontFolder)), await picturePainter(fontFolder), report)
})
