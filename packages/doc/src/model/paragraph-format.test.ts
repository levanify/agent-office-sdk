import { element } from '@office/ooxml'
import { describe, expect, it } from 'vitest'
import { readParagraph } from './paragraph-format.ts'
import { readTheme } from './theme.ts'

const spacing = (line: string, rule: string) => { const { line: read, lineRule } = readParagraph(readTheme(undefined), element('w:pPr', {}, [element('w:spacing', { 'w:line': line, 'w:lineRule': rule })])); return [lineRule, read?.toFixed(3)] }

describe('the space between lines', () => {
  it('W04 is the same whether a file writes it as a number or with a unit', () => {
    expect([spacing('259', 'auto'), spacing('12.95pt', 'auto'), spacing('12pt', 'auto')]).toEqual([['auto', '1.079'], ['auto', '1.079'], ['auto', '1.000']])
    expect([spacing('300', 'exact'), spacing('15pt', 'exact')]).toEqual([['exact', '15.000'], ['exact', '15.000']])
  })
})
