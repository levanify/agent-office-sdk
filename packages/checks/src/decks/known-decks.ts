import { OfficePackage, textOfBytes } from '@office/ooxml'
import { changedFile } from './try-deck.ts'

function slidePaths(bytes: Uint8Array): readonly string[] {
  const file = OfficePackage.open(bytes), text = (path: string): string => textOfBytes(file.bytes(path) ?? new Uint8Array()), main = text('ppt/presentation.xml'), relations = text('ppt/_rels/presentation.xml.rels')
  return [...main.matchAll(/<p:sldId [^>]*r:id="([^"]+)"/g)].map(([, id]) => { const one = new RegExp(`<Relationship [^>]*Id="${id}"[^>]*>`).exec(relations)?.[0] ?? ''; return `ppt/${/Target="([^"]+)"/.exec(one)?.[1] ?? ''}` })
}
export const slideText = (bytes: Uint8Array, slide: number): string => textOfBytes(OfficePackage.open(bytes).bytes(slidePaths(bytes)[slide - 1] ?? '') ?? new Uint8Array())
export function withSlide(bytes: Uint8Array, slide: number, change: (xml: string) => string): Uint8Array {
  const wanted = slidePaths(bytes)[slide - 1]
  return changedFile(bytes, (path, text) => (path === wanted ? change(text) : text))
}
