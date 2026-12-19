import { workerData } from 'node:worker_threads'
import { setTimeout } from 'node:timers/promises'
import { registryOf, Workbench, workFor } from '@office/server'
import { z } from 'zod'
import { notes } from '../server/notes-served.ts'

workFor(async (report) => {
  await setTimeout(z.object({ wait: z.number() }).parse(workerData).wait)
  return new Workbench(registryOf([notes]), undefined, report)
})
