export function every(milliseconds: number, go: () => void): () => void {
  const timer = setInterval(go, milliseconds)
  timer.unref()
  return () => { clearInterval(timer) }
}
