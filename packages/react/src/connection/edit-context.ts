import type { Context } from '@office/core'
import { freshId } from './calls.ts'

export class EditContext {
  readonly #author: string
  #lacked = false
  readonly #name: string
  constructor(author: string, name: string) { this.#author = author; this.#name = name }
  get lacked(): boolean { return this.#lacked }
  fresh(): Context {
    this.#lacked = false
    const missing = (): undefined => { this.#lacked = true; return undefined }
    return { ids: { next: () => freshId(16) }, author: this.#author, authorName: this.#name, now: new Date().toISOString(), linked: missing, upload: missing, source: missing, leaveToServer: missing }
  }
}
