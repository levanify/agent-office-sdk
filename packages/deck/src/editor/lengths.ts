export interface LengthUnit { readonly sign: 'cm' | 'in'; readonly points: number }
export const lengthUnit = (locale: string): LengthUnit => (/-(US|LR|MM)\b/i.test(locale) || locale === 'en' ? { sign: 'in', points: 72 } : { sign: 'cm', points: 72 / 2.54 })
export const inUnit = (points: number, unit: LengthUnit): string => (points / unit.points).toFixed(2)
export const useLength = (): LengthUnit => lengthUnit(navigator.language)
