import { copyFileSync, existsSync, mkdirSync, readFileSync, rmSync, writeFileSync } from 'node:fs'
import { join } from 'node:path'
import { z } from 'zod'
import { fingerprint } from '../expanded/catalog.ts'
import { sha } from './digest.ts'
import type { Outcome, Papers } from './drive.ts'
import { programs, type Program } from './programs.data.ts'
import { captureFile } from './scripts.data.ts'
import type { Specimen } from './specimen.ts'

const outcome = z.discriminatedUnion('kind', [
  z.strictObject({ kind: z.literal('saved'), live: z.record(z.string(), z.string()) }),
  z.strictObject({ kind: z.literal('refused'), says: z.string() }),
  z.strictObject({ kind: z.literal('access'), title: z.string() }),
  z.strictObject({ kind: z.literal('dialog'), title: z.string() }),
  z.strictObject({ kind: z.literal('too slow'), seconds: z.number() }),
])
const digest = z.string().regex(/^[a-f0-9]{64}$/)
const capture = z.strictObject({
  fixture: z.string(),
  program: z.enum(['Excel', 'PowerPoint', 'Word']),
  input: digest,
  script: digest,
  on: z.string(),
  outcome,
  saved: digest.optional(),
  printed: digest.optional(),
})
export type Capture = z.infer<typeof capture>
export type Naming = 'own names' | 'same three names'

export class Store {
  readonly #folder: string
  readonly #naming: Naming
  constructor(folder: string, naming: Naming) {
    this.#folder = folder
    this.#naming = naming
    for (const one of ['files', 'kept']) mkdirSync(join(folder, one), { recursive: true })
  }
  #stem(program: Program, name: string, input: string): string {
    return program.toLowerCase() + '-' + name + '-' + input.slice(0, 8)
  }
  papers({ program, name }: Specimen, input: string): Papers {
    const stem = join(this.#folder, 'files', this.#naming === 'own names' ? this.#stem(program, name, input) : 'specimen'),
      { ending } = programs[program]
    return { source: stem + '.' + ending, saved: stem + '-saved.' + ending, printed: stem + '-' + ending + '.pdf' }
  }
  lay(papers: Papers, bytes: Uint8Array): void {
    for (const old of [papers.saved, papers.printed]) rmSync(old, { force: true })
    writeFileSync(papers.source, bytes)
  }
  #kept(specimen: Specimen, input: string, ending: string): string {
    return join(this.#folder, 'kept', this.#stem(specimen.program, specimen.name, input) + ending)
  }
  keep(specimen: Specimen, input: string, papers: Papers, result: Outcome): Capture {
    const { ending } = programs[specimen.program],
      done = result.kind === 'saved',
      savedAt = this.#kept(specimen, input, '-saved.' + ending),
      printedAt = this.#kept(specimen, input, '.pdf')
    if (done) {
      copyFileSync(papers.saved, savedAt)
      if (existsSync(papers.printed)) copyFileSync(papers.printed, printedAt)
    }
    const kept: Capture = {
      fixture: specimen.name,
      program: specimen.program,
      input,
      script: fingerprint(captureFile[specimen.program]),
      on: new Date().toISOString(),
      outcome: result,
      ...(done ? { saved: sha(readFileSync(savedAt)) } : {}),
      ...(done && existsSync(papers.printed) ? { printed: sha(readFileSync(printedAt)) } : {}),
    }
    writeFileSync(this.#kept(specimen, input, '.json'), JSON.stringify(kept, undefined, 2) + '\n')
    return kept
  }
  found(specimen: Specimen, input: string): Capture | undefined {
    const at = this.#kept(specimen, input, '.json')
    return existsSync(at) ? capture.parse(JSON.parse(readFileSync(at, 'utf8'))) : undefined
  }
  current(specimen: Specimen, input: string): Capture | undefined {
    const one = this.found(specimen, input)
    return one !== undefined &&
      one.input === input &&
      one.script === fingerprint(captureFile[specimen.program]) &&
      (one.outcome.kind === 'saved' || one.outcome.kind === 'refused')
      ? one
      : undefined
  }
  saved(specimen: Specimen, one: Capture): Uint8Array {
    const bytes = readFileSync(this.#kept(specimen, one.input, '-saved.' + programs[specimen.program].ending))
    if (sha(bytes) !== one.saved) throw new Error(specimen.name + ' was changed after Office saved it')
    return new Uint8Array(bytes)
  }
  printed(specimen: Specimen, one: Capture): Uint8Array | undefined {
    if (one.printed === undefined) return undefined
    const bytes = readFileSync(this.#kept(specimen, one.input, '.pdf'))
    if (sha(bytes) !== one.printed) throw new Error(specimen.name + ' has a PDF that was changed after Office wrote it')
    return new Uint8Array(bytes)
  }
}
