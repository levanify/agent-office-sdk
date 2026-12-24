import { usePart } from '@office/draw/editor'
import type { ReactNode } from 'react'
import type { Desk } from './desk.ts'
import type { Link, Sheet } from './page-reads.ts'

const nameOf = ({ url, name, target }: Link, number: number): string => {
  if (url !== undefined) return `Web link ${number}`
  return name === undefined ? `Link ${number} to page ${target}` : `${name}, page ${target}`
}

export function LinksLayer({
  desk,
  page,
  sheet,
}: {
  readonly desk: Desk
  readonly page: number
  readonly sheet: Pick<Sheet, 'width' | 'height'>
}): ReactNode {
  const { reads, view, choose } = desk
  const key = String(page)
  const { value: links = [] } = usePart(reads.links, key, () => reads.links.read(key))
  return links.map((link, i) => {
    const [x, y, width, height] = link.bounds
    const name = nameOf(link, i + 1)
    return (
      <button
        key={link.id}
        type="button"
        className="pdf-link"
        aria-label={name}
        title={link.url ?? name}
        style={{
          left: `${(x * 100) / sheet.width}%`,
          top: `${(y * 100) / sheet.height}%`,
          width: `${(width * 100) / sheet.width}%`,
          height: `${(height * 100) / sheet.height}%`,
        }}
        onClick={() => {
          if (link.url !== undefined) choose({ kind: 'web', page, address: link.url, at: { x, y: y + height } })
          else if (link.target !== undefined) view.goTo(link.target)
        }}
      />
    )
  })
}
