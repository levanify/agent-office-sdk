const first = 2_166_136_261, step = 16_777_619
export function hashed(text: string, from = first): number {
  let hash = from
  for (let i = 0; i < text.length; i++) hash = Math.imul(hash ^ text.charCodeAt(i), step)
  return hash >>> 0
}
