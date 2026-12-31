import { Schema, type Result } from 'effect'
import { attempt } from './attempt.ts'

export class BrokenXml extends Schema.TaggedError<BrokenXml, { readonly brand: unique symbol }>()('BrokenXml', {
  message: Schema.String,
}) {}
export class NotAnOfficeFile extends Schema.TaggedError<NotAnOfficeFile, { readonly brand: unique symbol }>()(
  'NotAnOfficeFile',
  {
    message: Schema.String,
    cause: Schema.optionalKey(Schema.Unknown),
  },
) {}
export type Damage = BrokenXml | NotAnOfficeFile

export function broken(message: string): never {
  throw new BrokenXml({ message })
}
export function notOffice(message: string): never {
  throw new NotAnOfficeFile({ message })
}
export const reading = <T>(work: () => T): Result.Result<T, Damage> => attempt(work, BrokenXml, NotAnOfficeFile)
export const damageInWords = (problem: Damage, name: string): string =>
  problem._tag === 'BrokenXml' ? `${name} is damaged, so we cannot read it. ${problem.message}` : problem.message
