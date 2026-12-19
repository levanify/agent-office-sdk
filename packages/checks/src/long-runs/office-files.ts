import { readdirSync, readFileSync, statSync } from 'node:fs'
import { basename, join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { BrokenXml, NotAnOfficeFile, OfficePackage } from '@office/ooxml'

const folders = ['apache-poi/test-data', 'open-xml-sdk/test', 'betteroffice', 'univer', 'univer-workspace'], reference = fileURLToPath(new URL('../../../../reference/', import.meta.url)), largest = 400_000
export type Ending = 'xlsx' | 'pptx' | 'docx'
export interface OfficeFile<Opened> { readonly name: string; readonly opened: Opened }
function list(ending: Ending): readonly string[] {
  return folders.flatMap((folder) => { const at = join(reference, folder); return (statSync(at, { throwIfNoEntry: false })?.isDirectory() === true ? readdirSync(at, { recursive: true, encoding: 'utf8' }) : []).map((path) => join(at, path)) })
    .filter((path) => path.endsWith(`.${ending}`) && !/\/(?:node_modules|\.git)\/|\/~\$/.test(path) && statSync(path).size < largest).toSorted()
}
const madeByOffice = (bytes: Uint8Array): boolean => /<(?:\w+:)?Application>Microsoft /.test(OfficePackage.open(bytes).text('docProps/app.xml') ?? '')
export class OfficeFiles<Opened> {
  readonly #paths: readonly string[]
  readonly #open: (bytes: Uint8Array, name: string) => Opened | undefined
  readonly #left = new Set<string>()
  constructor(ending: Ending, open: (bytes: Uint8Array, name: string) => Opened | undefined) { this.#paths = list(ending); this.#open = open }
  get count(): number { return this.#paths.length - this.#left.size }
  #opens(path: string): Opened | undefined { const bytes = new Uint8Array(readFileSync(path)); try { return madeByOffice(bytes) ? this.#open(bytes, basename(path)) : undefined } catch (error) { if (error instanceof NotAnOfficeFile || error instanceof BrokenXml) return undefined; throw error } }
  readonly for = (seed: number): OfficeFile<Opened> => {
    for (let turn = 0; turn < this.#paths.length; turn++) {
      const path = this.#paths[(seed * 7 + turn) % this.#paths.length] ?? '', opened = this.#left.has(path) ? undefined : this.#opens(path)
      if (opened !== undefined) return { name: path.slice(reference.length), opened }
      this.#left.add(path)
    }
    throw new Error(`None of the ${this.#paths.length} files in ${reference} was made by Office and opens`)
  }
}
