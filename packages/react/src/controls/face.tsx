import type { ReactNode } from 'react'

const initialsOf = (name: string): string => { const words = name.trim().split(/\s+/); return `${words[0]?.[0] ?? '?'}${words.length > 1 ? words.at(-1)?.[0] ?? '' : ''}`.toUpperCase() }
export function Face({ name, colour, says }: { readonly name: string; readonly colour: string; readonly says?: string | undefined }): ReactNode {
  return <span className="ao-face" style={{ backgroundColor: colour }} title={says ?? name} role="img" aria-label={says ?? name}>{initialsOf(name)}</span>
}
