import { spawnSync } from 'node:child_process'
import { copyFileSync, existsSync, mkdirSync, readFileSync, rmSync, writeFileSync } from 'node:fs'
import { join } from 'node:path'
import { Schema } from 'effect'
import { oneBy, taking } from '@office/core'
import { fingerprint } from '../expanded/catalog.ts'
import { sha } from './digest.ts'
import type { Outcome, Papers } from './drive.ts'
import { type OtherEnding, programs, type Program } from './programs.data.ts'
import { scriptFor } from './scripts.ts'
import type { Specimen } from './specimen.ts'

const outcome = oneBy('kind', [
  taking({ kind: Schema.Literal('saved'), live: Schema.Record(Schema.String, Schema.String) }),
  taking({ kind: Schema.Literal('refused'), says: Schema.String }),
  taking({ kind: Schema.Literal('access'), title: Schema.String }),
  taking({ kind: Schema.Literal('dialog'), title: Schema.String }),
  taking({ kind: Schema.Literal('too slow'), seconds: Schema.Finite }),
])
const digest = Schema.String.check(Schema.isPattern(/^[a-f0-9]{64}$/))
const capture = taking({
  fixture: Schema.String,
  program: Schema.Literals(['Excel', 'PowerPoint', 'Word']),
  input: digest,
  script: digest,
  on: Schema.String,
  outcome,
  saved: Schema.optional(digest),
  printed: Schema.optional(digest),
})
export type Capture = typeof capture.Type
const untouched = new TextEncoder().encode('Office has not written this file yet')
const writtenByOffice = (path: string): boolean => existsSync(path) && sha(readFileSync(path)) !== sha(untouched)

const savedEnding = ({ program, ending, savesInPlace }: Specimen): string =>
  savesInPlace === true && ending !== undefined ? ending : programs[program].ending

const scriptOf = ({ program, savesInPlace, tries }: Specimen): string =>
  fingerprint(scriptFor(program, savesInPlace === true, tries !== undefined))

export class Altered extends Error {}
export class Busy extends Error {
  constructor(program: Program) {
    super('Another run is using the ' + program + ' files of this folder')
  }
}
const isRunning = (id: number): boolean => spawnSync('ps', ['-p', String(id)]).status === 0
export class Store {
  readonly #folder: string
  constructor(folder: string) {
    this.#folder = folder
    for (const one of ['files', 'kept']) mkdirSync(join(folder, one), { recursive: true })
  }
  async alone<T>(program: Program, work: () => Promise<T>): Promise<T> {
    const mark = join(this.#folder, 'running-' + program.toLowerCase())
    if (existsSync(mark) && isRunning(Number(readFileSync(mark, 'utf8')))) throw new Busy(program)
    rmSync(mark, { force: true })
    writeFileSync(mark, String(process.pid), { flag: 'wx' })
    try {
      return await work()
    } finally {
      rmSync(mark, { force: true })
    }
  }
  #stem(program: Program, name: string, input: string): string {
    return program.toLowerCase() + '-' + name + '-' + input.slice(0, 8)
  }
  papers(program: Program, other?: OtherEnding, savesInPlace = false): Papers {
    const stem = join(this.#folder, 'files', 'folder-check-1'),
      { ending } = programs[program],
      source = stem + '.' + (other ?? ending)
    return {
      source,
      saved: savesInPlace ? source : stem + '-saved.' + ending,
      printed: stem + '-' + ending + '.pdf',
    }
  }
  lay(program: Program, papers: Papers, bytes: Uint8Array): void {
    for (const next of [papers.saved, papers.printed])
      if (programs[program].savesOver) writeFileSync(next, untouched)
      else rmSync(next, { force: true })
    writeFileSync(papers.source, bytes)
  }
  #kept(specimen: Specimen, input: string, ending: string): string {
    return join(this.#folder, 'kept', this.#stem(specimen.program, specimen.name, input) + ending)
  }
  keep(specimen: Specimen, input: string, papers: Papers, said: Outcome): Capture {
    const wrote =
        writtenByOffice(papers.saved) && (papers.saved !== papers.source || sha(readFileSync(papers.saved)) !== input),
      result: Outcome =
        said.kind === 'saved' && !wrote ? { kind: 'refused', says: 'It answered without saving a copy' } : said,
      done = result.kind === 'saved',
      savedAt = this.#kept(specimen, input, '-saved.' + savedEnding(specimen)),
      printedAt = this.#kept(specimen, input, '.pdf')
    if (done) {
      copyFileSync(papers.saved, savedAt)
      if (writtenByOffice(papers.printed)) copyFileSync(papers.printed, printedAt)
    }
    const kept: Capture = {
      fixture: specimen.name,
      program: specimen.program,
      input,
      script: scriptOf(specimen),
      on: new Date().toISOString(),
      outcome: result,
      ...(done ? { saved: sha(readFileSync(savedAt)) } : {}),
      ...(done && writtenByOffice(papers.printed) ? { printed: sha(readFileSync(printedAt)) } : {}),
    }
    writeFileSync(this.#kept(specimen, input, '.json'), JSON.stringify(kept, undefined, 2) + '\n')
    return kept
  }
  found(specimen: Specimen, input: string): Capture | undefined {
    const at = this.#kept(specimen, input, '.json')
    return existsSync(at) ? Schema.decodeUnknownSync(capture)(JSON.parse(readFileSync(at, 'utf8'))) : undefined
  }
  current(specimen: Specimen, input: string): Capture | undefined {
    const one = this.found(specimen, input)
    return one !== undefined &&
      one.input === input &&
      one.script === scriptOf(specimen) &&
      ['saved', 'refused', 'dialog'].includes(one.outcome.kind)
      ? one
      : undefined
  }
  saved(specimen: Specimen, one: Capture): Uint8Array {
    const bytes = readFileSync(this.#kept(specimen, one.input, '-saved.' + savedEnding(specimen)))
    if (sha(bytes) !== one.saved) throw new Altered(specimen.name + ' was changed after Office saved it')
    return new Uint8Array(bytes)
  }
  printed(specimen: Specimen, one: Capture): Uint8Array | undefined {
    if (one.printed === undefined) return undefined
    const bytes = readFileSync(this.#kept(specimen, one.input, '.pdf'))
    if (sha(bytes) !== one.printed)
      throw new Altered(specimen.name + ' has a PDF that was changed after Office wrote it')
    return new Uint8Array(bytes)
  }
}
