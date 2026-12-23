import { expect, it } from 'vitest'
import { pageManifest, pdfEngine } from '../public.ts'

const bytes = (text: string) => Uint8Array.from(text, (letter) => letter.charCodeAt(0))

it('L09 reopens a PDF snapshot with only the original page count and valid addresses [cap:PD-01]', () => {
  for (const pages of [1, 400, 10000]) {
    const saved = pageManifest(pages)
    expect(saved).toEqual(bytes('{"pages":' + String(pages) + '}'))
    const opened = pdfEngine.open(saved)
    expect(opened.count).toBe(pages)
    expect(opened.anchorFor('page ' + String(pages))).toBe('page ' + String(pages))
    expect(opened.anchorFor('page ' + String(pages + 1))).toBeUndefined()
    expect(pdfEngine.save(opened)).toEqual(saved)
  }
})

it('L09 rejects ambiguous or invalid page counts before opening a PDF selection [cap:PD-01]', () => {
  for (const bad of [
    '{"pages":1,"pages":2}',
    '{"pages":0}',
    '{"pages":1e2}',
    '{"pages":10001}',
    '{"pages":1,"source":"x"}',
    '{"pages":',
    ' '.repeat(100000) + '{"pages":2}',
  ]) {
    expect(() => pdfEngine.open(bytes(bad))).toThrow()
  }
  for (const count of [0, 10001, 1.5]) expect(() => pageManifest(count)).toThrow()
})
