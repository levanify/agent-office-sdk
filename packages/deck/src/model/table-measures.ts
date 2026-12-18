const sizes = [14, 12, 11, 10, 9] as const, smallest = 8, usualHeight = 29.2, leastHeight = 17, around = 14.4
export interface TableRoom { readonly rows: number; readonly top: number; readonly slideHeight: number; readonly height: number | undefined; readonly widths: readonly number[]; readonly words: readonly (readonly string[])[]; readonly numbers: readonly boolean[] }
export function measuresFor({ rows, top, slideHeight, height, widths, words, numbers }: TableRoom): { readonly row: number; readonly size: number } {
  const row = height === undefined ? Math.max(leastHeight, Math.min(usualHeight, (slideHeight * 0.915 - top) / rows)) : height / rows
  const letters = widths.map((_, column) => Math.max(0, ...words.map((line) => line[column] ?? '').flatMap((text) => (numbers[column] === true ? [text] : text.split(/\s+/))).map((word) => word.length)))
  return { row, size: sizes.find((size) => size * 1.2 + 7.2 <= row * 0.95 && widths.every((width, column) => (letters[column] ?? 0) * size * 0.58 + around <= width)) ?? smallest }
}
