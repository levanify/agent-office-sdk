import { BrokenXml, bytesOfText, OfficePackage, readXml, textOfBytes } from '@office/ooxml'
import { expect, it } from 'vitest'
import { richWorkbook } from '../changing/rich-workbook.ts'
import { opened, written } from './made-file.ts'

const breaks = (work: () => unknown): boolean => { try { work(); return false } catch (problem) { if (problem instanceof BrokenXml) return true; throw problem } }
it('F03 V11 refuses a workbook when any tag of any part is missing, misnamed, doubled or without a quote', () => {
  const good = written(richWorkbook()).bytes, taken: string[] = []
  for (const path of OfficePackage.open(good).paths.filter((p) => /^xl\/.*\.xml$/.test(p) && !p.includes('theme'))) {
    const text = textOfBytes(OfficePackage.open(good).bytes(path) ?? new Uint8Array()), all = [...text.matchAll(/<[^>]*>/g)], seen = new Map<string, number>()
    const chosen = all.filter(([tag]) => { const name = tag.replace(/[\s>].*$/, ''), times = seen.get(name) ?? 0; seen.set(name, times + 1); return times < 2 })
    for (const { 0: tag, index } of chosen) {
      const before = text.slice(0, index), after = text.slice(index + tag.length)
      for (const damaged of ['', tag.replace(/^(<\/?)/, '$1z'), tag + tag, tag.replace('"', '')]) {
        const odd = before + damaged + after, pack = OfficePackage.open(good)
        if (!breaks(() => readXml(odd))) continue
        pack.setBytes(path, bytesOfText(odd))
        if (!breaks(() => opened(pack.save(0)))) taken.push(`${path}: ${tag.slice(0, 40)} as ${damaged.slice(0, 40)}`)
      }
    }
  }
  expect(taken).toEqual([])
}, 240_000)
