import { registryOf, Workbench, workFor, type Served } from '@office/server'
import { notes } from './notes-served.ts'

const hard: Served = {
  ...notes,
  readOffice: (bytes, name) => {
    const eaten: Uint8Array[] = [], listed: number[][] = []
    while (name === 'endless.txt') listed.length = 0
    while (name === 'outside.txt') eaten.push(new Uint8Array(8_000_000).fill(1))
    while (name === 'hungry.txt') listed.push(Array.from({ length: 1_000_000 }, (_, i) => i / 3))
    if (name === 'dies.txt') process.exit(3)
    if (name === 'throws.txt') throw new Error('An unforeseen part')
    return notes.readOffice(bytes, name)
  },
}
workFor((report) => Promise.resolve(new Workbench(registryOf([hard]), undefined, report)))
