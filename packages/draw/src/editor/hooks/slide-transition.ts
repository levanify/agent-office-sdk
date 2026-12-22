import type { Stop } from './lifetime.ts'
export function motionAllowed(surface: HTMLElement): boolean {
  return surface.ownerDocument.defaultView?.matchMedia('(prefers-reduced-motion: reduce)').matches === false
}
export function slideTransition(
  surface: HTMLElement,
  effect: 'fade' | 'push' | 'wipe' | 'none' | 'morph' | undefined,
  duration: number,
): Stop {
  if (effect === undefined || effect === 'none' || !motionAllowed(surface)) return () => undefined
  const start =
    effect === 'fade' || effect === 'morph'
      ? { opacity: 0 }
      : effect === 'push'
        ? { transform: 'translateX(100%)' }
        : { clipPath: 'inset(0 0 0 100%)' }
  const animation = surface.animate([start, { opacity: 1, transform: 'none', clipPath: 'inset(0)' }], duration)
  return () => animation.cancel()
}
