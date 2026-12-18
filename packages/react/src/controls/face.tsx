import type { ReactNode } from 'react'

const initialsOf = (name: string): string => { const words = name.trim().split(/\s+/); return `${words[0]?.[0] ?? '?'}${words.length > 1 ? words.at(-1)?.[0] ?? '' : ''}`.toUpperCase() }
const weights: readonly number[] = [0.299, 0.587, 0.114]
const isLight = (colour: string): boolean => /^#[\da-f]{6}$/i.test(colour) && weights.reduce((sum, weight, at) => sum + weight * Number.parseInt(colour.slice(1 + at * 2, 3 + at * 2), 16), 0) > 150
export function Face({ name, colour, says }: { readonly name: string; readonly colour: string; readonly says?: string | undefined }): ReactNode {
  return <span className="ao-face" style={{ backgroundColor: colour }} data-light={isLight(colour) ? 'yes' : undefined} title={says ?? name} role="img" aria-label={says ?? name}>{initialsOf(name)}</span>
}
