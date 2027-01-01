import { fileWorkers } from '@office/server'

const workers = fileWorkers(
  new URL('../../../draw/fonts/', import.meta.url),
  (error) => {
    throw error
  },
  { workers: 1, secondsToStart: 300 },
)
await workers.run('countPages', { bytes: new Uint8Array(), name: 'empty.pptx' }, ['tests'])
await workers.close()
