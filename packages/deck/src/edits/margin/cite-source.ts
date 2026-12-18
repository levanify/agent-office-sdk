import { defineEditLike } from '@office/core'
import { citeSource as onAnyFile } from '@office/draw'

export const citeSource = defineEditLike({ name: 'citeSource', like: onAnyFile, example: { at: 'Slide 1/Title 1', web: 'https://example.com/report', quote: '12%' } })
