export function moveInGrid(grid: Element, from: EventTarget, by: 1 | -1): void {
  if (!(from instanceof HTMLElement)) return
  const cell = from.closest<HTMLTableCellElement>('td, th'), rows = [...grid.querySelectorAll('tr')], next = rows[rows.findIndex((row) => row === cell?.parentElement) + by]?.cells[cell?.cellIndex ?? 0]?.querySelector('input')
  next?.focus()
  next?.select()
}
