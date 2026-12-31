import { workerData } from 'node:worker_threads'
import { registryOf, Workbench, workFor } from '@office/server'
import { Schema } from 'effect'
import { notes } from '../server/notes-served.ts'

const { wait } = Schema.decodeUnknownSync(Schema.Struct({ wait: Schema.Finite }))(workerData),
  from = performance.now()
while (performance.now() - from < wait) Math.random()
workFor((report) => Promise.resolve(new Workbench(registryOf([notes]), undefined, report)))
