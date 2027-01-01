import { Schema } from 'effect'
import { readFileSync } from 'node:fs'
import { runPartition } from './release/model-trials.ts'

const input = Schema.decodeUnknownSync(Schema.Json)(JSON.parse(readFileSync(0, 'utf8')))
process.stdout.write(JSON.stringify(await runPartition(input)) + '\n')
