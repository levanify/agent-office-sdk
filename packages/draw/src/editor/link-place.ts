interface Point { readonly x: number; readonly y: number }
const card = { width: 320, height: 130, away: 22, gap: 8 } as const

export function besideWords(words: { readonly x: number; readonly top: number; readonly bottom: number }, room: { readonly width: number; readonly height: number }): Point {
  const low = words.bottom + card.gap, isLow = low + card.height > room.height
  return { x: Math.max(card.away, Math.min(room.width - card.width, words.x)), y: isLow ? Math.max(card.gap, words.top - card.height) : low }
}
