import { z } from 'zod'
import { readFileSync } from 'node:fs'
import { runPartition } from './release/model-trials.ts'

const input = z.json().parse(JSON.parse(readFileSync(0, 'utf8')))
process.stdout.write(JSON.stringify(await runPartition(input)) + '\n')
