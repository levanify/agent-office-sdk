import { OfficePackage, type Relation } from './office-package.ts'

const isOrigin = (r: Relation): boolean => r.type.endsWith('/digital-signature/origin')
export const isSigned = (bytes: Uint8Array): boolean => OfficePackage.open(bytes).relations('').some(isOrigin)
export function withoutSignature(bytes: Uint8Array): Uint8Array {
  const pack = OfficePackage.open(bytes), top = pack.relations(''), gone = new Set<string>(), waiting = top.filter((r) => isOrigin(r) && !r.external).map((r) => r.target)
  if (!top.some(isOrigin)) return bytes
  for (let path = waiting.pop(); path !== undefined; path = waiting.pop()) if (!gone.has(path)) { gone.add(path); for (const r of pack.relations(path)) if (!r.external) waiting.push(r.target) }
  for (const path of gone) if (pack.has(path)) pack.remove(path)
  pack.setRelations('', top.filter((r) => !isOrigin(r)))
  return pack.save()
}
