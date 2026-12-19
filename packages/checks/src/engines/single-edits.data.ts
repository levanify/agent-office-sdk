import type { May } from './kept-parts.ts'

export const touchings = ['nothing', 'a typed cell', 'the look of a cell', 'a new sheet', 'the words of a shape', 'the place of a shape', 'a new slide', 'the words of a paragraph', 'the look of words', 'a new paragraph'] as const
export type Touching = (typeof touchings)[number]
export const mayChange: Readonly<Record<Touching, readonly May[]>> = { 'nothing': [], 'a typed cell': [], 'the look of a cell': [], 'a new sheet': [], 'the words of a shape': [], 'the place of a shape': [], 'a new slide': [], 'the words of a paragraph': [], 'the look of words': [], 'a new paragraph': [] }
