import type { StoryText } from './story-parts.ts'

export const otherScripts = 'East Asian and right-to-left letters use the main font of their text.'
const eastern = /[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\p{Script=Hangul}]/u,
  complex = /[\p{Script=Arabic}\p{Script=Hebrew}\p{Script=Thai}\p{Script=Devanagari}]/u
export const usesOtherFont = ({ text, look }: StoryText): boolean =>
  (look.eastAsianFont !== look.font && eastern.test(text)) || (look.complexFont !== look.font && complex.test(text))
