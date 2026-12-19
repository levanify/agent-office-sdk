import { workerData } from 'node:worker_threads'
import { registryOf, Workbench, workFor } from '@office/server'
import { z } from 'zod'
import { notes } from '../server/notes-served.ts'

const { wait } = z.object({ wait: z.number() }).parse(workerData), from = performance.now()
while (performance.now() - from < wait) Math.random()
workFor((report) => Promise.resolve(new Workbench(registryOf([notes]), undefined, report)))
