const prefix = 'data:image/svg+xml;base64,'
export function unpackedDrawing(packed: string): Promise<string> {
  const bytes = Uint8Array.from(atob(packed), (letter) => letter.charCodeAt(0)),
    out = new Blob([bytes]).stream().pipeThrough(new DecompressionStream('gzip'))
  return new Response(out).text().then((text) => prefix + btoa(text))
}
export function freshName(): string {
  return Array.from(crypto.getRandomValues(new Uint32Array(3)), (n) => n.toString(36)).join('')
}
