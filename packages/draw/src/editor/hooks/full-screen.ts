import { Lifetime } from './lifetime.ts'

export const fullScreen = (left: () => void, report: () => void) => (element: HTMLDivElement): (() => void) => {
  const lifetime = new Lifetime()
  lifetime.listen<DocumentEventMap, 'fullscreenchange'>(document, 'fullscreenchange', () => { if (document.fullscreenElement === null) left() })
  element.requestFullscreen().catch(report)
  element.focus({ preventScroll: true })
  return () => { lifetime.close(); if (document.fullscreenElement === element) document.exitFullscreen().catch(report) }
}
