import type { ActionName, Refusal } from '@office/core'

export interface Body { readonly [field: string]: unknown }
export interface OldVersion {
  readonly version: string
  readonly replaced: string
  readonly ends?: string
  readonly request: (action: ActionName, input: unknown) => unknown
  readonly reply: (action: ActionName, reply: Body) => Body
  readonly refusal: (action: ActionName, refusal: Refusal) => Refusal
}
export const oldVersions: readonly OldVersion[] = []
