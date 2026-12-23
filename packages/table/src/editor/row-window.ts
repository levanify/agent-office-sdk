import { useState } from 'react'
import { scrolledTo, watchSize } from '@office/draw/editor'
const extra = 8
export function useRowWindow(height: number) {
  const [area, set] = useState({ first: 0, count: 40 })
  const update = (box: HTMLDivElement) => {
    const { y, height: size } = scrolledTo(box)
    const first = Math.max(0, Math.floor(y / height) - extra),
      count = Math.ceil(size / height) + 2 * extra + 1
    set((prev) => (prev.first === first && prev.count === count ? prev : { first, count }))
  }
  const [measure] = useState(() => (box: HTMLDivElement | null) => {
    if (box === null) return
    const change = () => update(box)
    change()
    return watchSize(box, change)
  })
  return { area, measure, update }
}
