import { OpenArtifact, type RawEdit } from '@office/core'
import { doc, documentPages, layOutInSteps, type Doc, type DocReader, type DocumentPages, type PagesInSteps, type Typing } from '@office/doc'
import { seededNumbers, type FontBook } from '@office/draw'
import { RandomEdits } from './random-edits.ts'
import { contextFrom, settling } from './sample-document.ts'

export function whatDiffers(kept: DocumentPages, fresh: DocumentPages): string | undefined {
  if (kept.count !== fresh.count) return `${kept.count} pages instead of ${fresh.count}`
  for (let i = 0; i < fresh.count; i++) if (JSON.stringify(kept.page(i)) !== JSON.stringify(fresh.page(i))) return `page ${i + 1} of ${fresh.count} is drawn differently`
  return undefined
}
function calledCurrentTooEarly(slow: PagesInSteps, fresh: DocumentPages, stops: number): string | undefined {
  for (let n = 0; n < stops; n++) {
    if (slow.go(() => true)) return undefined
    for (let at = 0; at < slow.count; at++) if (slow.isCurrent(at) && JSON.stringify(slow.page(at)) !== JSON.stringify(fresh.page(at))) return `page ${at + 1} was called up to date too early`
  }
  return undefined
}
export interface PagesRan { readonly edits: number; readonly typed: number; readonly wrong: string | undefined }
export function runPages(seed: number, length: number, start: Uint8Array, fonts: FontBook): PagesRan {
  const numbers = seededNumbers(seed), random = new RandomEdits(numbers), context = contextFrom(`p${seed}x`), file = new OpenArtifact<DocReader, Doc>(doc, start), said: string[] = []
  let pages = documentPages(file.reader, fonts), edits = 0, typed = 0
  const wrong = (why: string): PagesRan => ({ edits, typed, wrong: `${why}\n${said.slice(-5).join('\n')}` })
  for (let i = 0; i < length; i++) {
    const step: RawEdit = random.step(file.reader)
    said.push(JSON.stringify(step))
    if ('refusal' in file.request([step], context, settling)) continue
    edits++
    const slow = layOutInSteps(file.reader, fonts, pages), fresh = documentPages(file.reader, fonts), early = calledCurrentTooEarly(slow, fresh, numbers() < 0.5 ? 3 : 0)
    if (early !== undefined) return wrong(early)
    slow.go()
    const differs = whatDiffers(slow, fresh)
    if (differs !== undefined) return wrong(differs)
    pages = slow
    const { paragraphs } = file.reader, p = paragraphs[Math.floor(numbers() * paragraphs.length)], block = p === undefined ? undefined : file.reader.blocks.find((b) => b.element === p)?.id
    if (block === undefined || p === undefined) continue
    const at = Math.floor(numbers() * (file.reader.inline(p).text.length + 1)), typing: Typing = { block, from: at, to: at, text: 'typed words ' }
    said.push(JSON.stringify(typing))
    typed++
    const shown = documentPages(file.reader, fonts, pages, typing), other = whatDiffers(shown, documentPages(file.reader, fonts, undefined, typing)) ?? (shown.caretAt({ block, offset: at + 12 }) === undefined ? 'no caret while typing' : undefined)
    if (other !== undefined) return wrong(`while typing: ${other}`)
    pages = shown
  }
  return { edits, typed, wrong: undefined }
}
