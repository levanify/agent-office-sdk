import type { Stop } from './lifetime.ts'
export function slideTransition(
  surface: HTMLElement,
  effect: 'fade' | 'push' | 'wipe' | 'none' | 'morph' | undefined,
  duration: number,
): Stop {
  const screen = surface.ownerDocument.defaultView
  if (
    screen === null ||
    effect === undefined ||
    effect === 'none' ||
    screen.matchMedia('(prefers-reduced-motion: reduce)').matches
  )
    return () => undefined
  const start =
    effect === 'fade' || effect === 'morph'
      ? { opacity: 0 }
      : effect === 'push'
        ? { transform: 'translateX(100%)' }
        : { clipPath: 'inset(0 0 0 100%)' }
  const animation = surface.animate([start, { opacity: 1, transform: 'none', clipPath: 'inset(0)' }], duration)
  return () => animation.cancel()
}
