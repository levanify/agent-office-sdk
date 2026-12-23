import { execFileSync } from 'node:child_process'

export function pagesOf(pdf: Uint8Array | undefined): readonly string[] {
  if (pdf === undefined) return []
  const all = execFileSync('pdftotext', ['-layout', '-', '-'], { input: pdf, encoding: 'utf8', maxBuffer: 1 << 28 })
  return all.split('\f').slice(0, -1)
}
