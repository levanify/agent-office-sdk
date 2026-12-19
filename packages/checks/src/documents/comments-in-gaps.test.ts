import type { RawEdit } from '@office/core'
import { describe, expect, it } from 'vitest'
import { openedFrom } from './sample-document.ts'
import { startWith } from './two-authors.ts'
import { unlikePairs } from './unlike-pairs.ts'

const start = (...texts: readonly string[]): Uint8Array => startWith([{ edit: 'insertBlocks', where: 'start', blocks: texts.map((paragraph) => ({ paragraph })) }])
const idsOf = (bytes: Uint8Array): readonly string[] => openedFrom(bytes).reader.blocks.map((b) => b.id)
const onWhole = (at: string): RawEdit => ({ edit: 'addComment', at, text: 'Why?' })
const onWords = (at: string, text: string): readonly RawEdit[] => [...new Set([text.slice(0, 1), text.slice(1), text])].filter((words) => words !== '').map((words) => ({ edit: 'addComment', at: `${at} "${words}"`, text: 'Why?' }))
const changing = (at: string, text: string): readonly RawEdit[] => [
  ...[0, 1, text.length].filter((offset) => offset <= text.length).map((offset) => ({ edit: 'splitParagraph', at, offset })), { edit: 'joinParagraphs', first: at }, { edit: 'setText', at, text: '' }, { edit: 'setText', at, text: 'New' }, { edit: 'setText', at, text: `${text}\nNew` }, { edit: 'setText', at, text: `New\n${text}` }, { edit: 'setText', at, text: '\n' },
]

describe('a comment in a paragraph that somebody else splits, joins or writes', () => {
  it.each([['words', ['One', 'Two', 'Three']], ['an empty line before', ['', 'Two', 'Three']], ['an empty line behind', ['One', '', 'Three']], ['empty lines only', ['', '', '']]] as const)('E02 stands at the same words in both orders, and after the change is taken back, with %s', (_what, texts) => {
    const bytes = start(...texts), ids = idsOf(bytes), comments = texts.flatMap((text, i) => [onWhole(ids[i] ?? ''), ...onWords(ids[i] ?? '', text)]), changes = texts.flatMap((text, i) => changing(ids[i] ?? '', text))
    expect(unlikePairs(bytes, comments, changes)).toEqual([])
    expect(unlikePairs(bytes, changes, comments)).toEqual([])
  }, 60_000)
})
